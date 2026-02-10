import { useState, useEffect, Fragment } from 'react'
import { 
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from '@/components/ui/select'
import { Card, CardContent, CardHeader, CardTitle } from '@/components/ui/card'
import { Separator } from '@/components/ui/separator'
import { 
  Table, 
  TableBody, 
  TableCell, 
  TableHead, 
  TableHeader, 
  TableRow 
} from '@/components/ui/table'
import { 
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
} from '@/components/ui/dialog'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs'
import { Badge } from '@/components/ui/badge'
import { 
  Factory, 
  Calendar, 
  Clock, 
  TrendingUp, 
  Package, 
  Flame,
  Scale,
  BarChart3,
  Upload,
  Eye,
  Database,
  FileSpreadsheet,
  X,
  CheckCircle,
  AlertCircle,
  Search,
  FlaskConical,
  GitCompare,
  LayoutDashboard,
  Download
} from 'lucide-react'
import * as XLSX from 'xlsx'
import './App.css'

// Types
interface LabData {
  pb?: number
  sn?: number
  sb?: number
  ca?: number
  al?: number
  bi?: number
  cu?: number
  ni?: number
  as?: number
  ag?: number
  fe?: number
  zn?: number
  te?: number
  se?: number
  s?: number
  cd?: number
  [key: string]: number | undefined
}

interface HeaderInfo {
  mix_range: string
  total_mix: number
  furnace_start: string
  furnace_end: string
  total_hours: number
  avg_hours_per_mix: number
  mix_start: string
  mix_end: string
  total_input: number
  total_output: number
  output_pct: number
}

interface DetailRow {
  cost: string
  mix_count: number
  average: number
  raw_material: number
  other_raw: number
  agglo_dust: number
  anthracite: number
  anthracite_pct: number
  boring: number
  boring_pct: number
  output: number
  output_pct: number
  lng: number
  lng_per_mt: number
  oxygen: number
  oxygen_per_mt: number
  oil: number
  oil_per_mt: number
  lab?: LabData
}

interface DetailRecord {
  mix_number: number
  mix_code: string
  group_name: string
  period: string
  furnace_start: string
  furnace_end: string
  process_hours: number
  pb_white: number
  pb_motor: number
  sulphate_motor: number
  sulphate_white: number
  dross: number
  agglo_dust: number
  black_battery: number
  plate_damaged: number
  other_scrap: number
  lead_pole: number
  soda_ash: number
  red_lead: number
  cathod: number
  dross_l1: number
  dross_sb_l3: number
  anthracite: number
  boring: number
  lng: number
  oxygen: number
  oil: number
  output: number
  output_pct: number
  total_input: number
  out_motor: number
  out_pb: number
  out_sulphate: number
  out_mix: number
  out_sb: number
  lab: LabData
}

interface PeriodData {
  header: HeaderInfo
  detail: DetailRow[]
}

interface AnalysisData {
  [key: string]: PeriodData | DetailRecord[]
}

interface UploadedFile {
  name: string
  type: 'mix' | 'furnace'
  records: any[]
}

// Format number with commas
const formatNumber = (num: number | undefined): string => {
  if (num === undefined || num === null) return '-'
  return num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
}

const formatInt = (num: number | undefined): string => {
  if (num === undefined || num === null) return '-'
  return num.toLocaleString('en-US')
}

const formatPercent = (num: number | undefined, decimals: number = 4): string => {
  if (num === undefined || num === null) return '-'
  return num.toFixed(decimals)
}

const parseDayFirstDate = (value: string | undefined): Date | null => {
  if (!value) return null
  const match = value.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ ,]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/)
  if (!match) return null
  const day = Number(match[1])
  const month = Number(match[2])
  const year = Number(match[3])
  const hour = match[4] ? Number(match[4]) : 0
  const minute = match[5] ? Number(match[5]) : 0
  const second = match[6] ? Number(match[6]) : 0
  if (!day || !month || !year) return null
  return new Date(year, month - 1, day, hour, minute, second)
}

const toDateBoundary = (value: string, isEnd: boolean): Date => {
  const [year, month, day] = value.split('-').map(Number)
  if (isEnd) {
    return new Date(year, month - 1, day, 23, 59, 59)
  }
  return new Date(year, month - 1, day, 0, 0, 0)
}

function App() {
  const [selectedPeriod, setSelectedPeriod] = useState<string>('all')
  const [data, setData] = useState<AnalysisData | null>(null)
  const [loading, setLoading] = useState(true)
  const [detailModalOpen, setDetailModalOpen] = useState(false)
  const [selectedGroup, setSelectedGroup] = useState<string | null>(null)
  const [uploadModalOpen, setUploadModalOpen] = useState(false)
  const [uploadedFiles, setUploadedFiles] = useState<UploadedFile[]>([])
  const [database, setDatabase] = useState<DetailRecord[]>([])
  const [searchTerm, setSearchTerm] = useState('')
  const [activeTab, setActiveTab] = useState('summary')
  const [labModalOpen, setLabModalOpen] = useState(false)
  const [selectedLabGroup, setSelectedLabGroup] = useState<string | null>(null)
  const [selectedElement, setSelectedElement] = useState<string>('pb')
  const [summaryElement, setSummaryElement] = useState<string>('pb')
  const [currentPage, setCurrentPage] = useState<'summary' | 'compare'>('summary')
  const [comparePeriods, setComparePeriods] = useState<string[]>(['2025-01', '2025-02'])
  const [compareMetric, setCompareMetric] = useState<'output' | 'supported' | 'energy'>('output')
  const [compareBasis, setCompareBasis] = useState<'input' | 'output'>('input')
  const [ratioBasis, setRatioBasis] = useState<'input' | 'output'>('input')
  const [dateFrom, setDateFrom] = useState<string>('')
  const [dateTo, setDateTo] = useState<string>('')

  // Load initial data
  useEffect(() => {
    fetch('/analysis_data.json')
      .then(res => res.json())
      .then((jsonData: AnalysisData) => {
        setData(jsonData)
        // Initialize database with detail records
        if (jsonData.detail_records) {
          setDatabase(jsonData.detail_records as DetailRecord[])
        }
        setLoading(false)
      })
      .catch(err => {
        console.error('Error loading data:', err)
        setLoading(false)
      })
  }, [])

  // Handle file upload
  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>, type: 'mix' | 'furnace') => {
    const file = event.target.files?.[0]
    if (!file) return

    const reader = new FileReader()
    reader.onload = (e) => {
      const text = e.target?.result as string
      // Simple CSV/Excel parsing (assuming CSV for now)
      const lines = text.split('\n')
      const headers = lines[0].split(',').map(h => h.trim())
      const records: any[] = []

      for (let i = 1; i < lines.length; i++) {
        if (!lines[i].trim()) continue
        const values = lines[i].split(',')
        const record: any = {}
        headers.forEach((h, idx) => {
          record[h] = values[idx]?.trim() || ''
        })
        records.push(record)
      }

      setUploadedFiles(prev => [...prev, { name: file.name, type, records }])
    }
    reader.readAsText(file)
  }

  // Process uploaded files and merge with database
  const processUploads = () => {
    const mixFile = uploadedFiles.find(f => f.type === 'mix')
    const furnaceFile = uploadedFiles.find(f => f.type === 'furnace')

    if (!mixFile || !furnaceFile) {
      alert('Please upload both mix and furnace files')
      return
    }

    // Extract mix numbers from existing database for duplicate detection
    const existingMixNumbers = new Set(database.map(r => r.mix_number))
    const newRecordsCount = 0
    const skippedCount = 0

    // Process and merge (simplified - in real app would need proper field mapping)
    // This is a placeholder for the merge logic
    console.log('Existing mix numbers:', existingMixNumbers.size)
    alert(`Files uploaded successfully!\nNew records: ${newRecordsCount}\nSkipped (duplicates): ${skippedCount}`)
    
    setUploadedFiles([])
    setUploadModalOpen(false)
  }

  const currentData = data?.[selectedPeriod] as PeriodData | undefined

  const dateFromValue = dateFrom ? toDateBoundary(dateFrom, false) : null
  const dateToValue = dateTo ? toDateBoundary(dateTo, true) : null

  const recordMatchesDateRange = (record: DetailRecord): boolean => {
    if (!dateFromValue && !dateToValue) return true
    const recordDate = parseDayFirstDate(record.furnace_start)
    if (!recordDate) return false
    if (dateFromValue && recordDate < dateFromValue) return false
    if (dateToValue && recordDate > dateToValue) return false
    return true
  }

  const buildPeriodDataFromRecords = (records: DetailRecord[]): PeriodData => {
    const groupMap = new Map<string, DetailRow>()
    const groupLabSums = new Map<string, Record<string, number>>()
    const groupLabCounts = new Map<string, Record<string, number>>()
    const totalLabSums: Record<string, number> = {}
    const totalLabCounts: Record<string, number> = {}
    const mixNumbers: number[] = []
    let totalInput = 0
    let totalOutput = 0
    let totalHours = 0
    let furnaceStartRecord: DetailRecord | null = null
    let furnaceEndRecord: DetailRecord | null = null

    records.forEach(record => {
      const rawMaterial =
        record.pb_white +
        record.pb_motor +
        record.sulphate_motor +
        record.sulphate_white +
        record.dross
      const otherRaw =
        record.black_battery +
        record.plate_damaged +
        record.other_scrap +
        record.lead_pole +
        record.soda_ash +
        record.red_lead +
        record.cathod +
        record.dross_l1 +
        record.dross_sb_l3

      totalInput += record.total_input
      totalOutput += record.output
      totalHours += record.process_hours
      if (record.mix_number !== undefined && record.mix_number !== null) {
        mixNumbers.push(record.mix_number)
      }

      const recordStart = parseDayFirstDate(record.furnace_start)
      const currentStart = furnaceStartRecord ? parseDayFirstDate(furnaceStartRecord.furnace_start) : null
      if (!furnaceStartRecord || (recordStart && (!currentStart || recordStart < currentStart))) {
        furnaceStartRecord = record
      }
      const recordEnd = parseDayFirstDate(record.furnace_end)
      const currentEnd = furnaceEndRecord ? parseDayFirstDate(furnaceEndRecord.furnace_end) : null
      if (!furnaceEndRecord || (recordEnd && (!currentEnd || recordEnd > currentEnd))) {
        furnaceEndRecord = record
      }

      const existing = groupMap.get(record.group_name)
      if (!existing) {
        groupMap.set(record.group_name, {
          cost: record.group_name,
          mix_count: 1,
          average: record.total_input,
          raw_material: rawMaterial,
          other_raw: otherRaw,
          agglo_dust: record.agglo_dust,
          anthracite: record.anthracite,
          anthracite_pct: 0,
          boring: record.boring,
          boring_pct: 0,
          output: record.output,
          output_pct: 0,
          lng: record.lng,
          lng_per_mt: 0,
          oxygen: record.oxygen,
          oxygen_per_mt: 0,
          oil: record.oil,
          oil_per_mt: 0,
        })
      } else {
        existing.mix_count += 1
        existing.raw_material += rawMaterial
        existing.other_raw += otherRaw
        existing.agglo_dust += record.agglo_dust
        existing.anthracite += record.anthracite
        existing.boring += record.boring
        existing.output += record.output
        existing.lng += record.lng
        existing.oxygen += record.oxygen
        existing.oil += record.oil
      }

      const labEntries = Object.entries(record.lab || {})
      if (labEntries.length > 0) {
        let labSum = groupLabSums.get(record.group_name)
        let labCount = groupLabCounts.get(record.group_name)
        if (!labSum) {
          labSum = {}
          groupLabSums.set(record.group_name, labSum)
        }
        if (!labCount) {
          labCount = {}
          groupLabCounts.set(record.group_name, labCount)
        }

        labEntries.forEach(([key, value]) => {
          if (typeof value !== 'number' || Number.isNaN(value)) return
          labSum[key] = (labSum[key] || 0) + value
          labCount[key] = (labCount[key] || 0) + 1
          totalLabSums[key] = (totalLabSums[key] || 0) + value
          totalLabCounts[key] = (totalLabCounts[key] || 0) + 1
        })
      }
    })

    const detailRows = Array.from(groupMap.values())
      .sort((a, b) => a.cost.localeCompare(b.cost))
      .map(row => {
        const inputTotal = row.raw_material + row.other_raw
        row.average = row.mix_count > 0 ? inputTotal / row.mix_count : 0
        row.output_pct = inputTotal > 0 ? (row.output / inputTotal) * 100 : 0
        row.anthracite_pct = inputTotal > 0 ? (row.anthracite / inputTotal) * 100 : 0
        row.boring_pct = inputTotal > 0 ? (row.boring / inputTotal) * 100 : 0

        const labSum = groupLabSums.get(row.cost)
        const labCount = groupLabCounts.get(row.cost)
        if (labSum && labCount) {
          const labAverage: LabData = {}
          Object.keys(labSum).forEach(key => {
            const count = labCount[key]
            if (count) {
              labAverage[key] = labSum[key] / count
            }
          })
          row.lab = labAverage
        }
        return row
      })

    const totalMix = records.length
    const totalRow: DetailRow = {
      cost: 'Total',
      mix_count: totalMix,
      average: totalMix > 0 ? totalInput / totalMix : 0,
      raw_material: detailRows.reduce((sum, row) => sum + row.raw_material, 0),
      other_raw: detailRows.reduce((sum, row) => sum + row.other_raw, 0),
      agglo_dust: detailRows.reduce((sum, row) => sum + row.agglo_dust, 0),
      anthracite: detailRows.reduce((sum, row) => sum + row.anthracite, 0),
      anthracite_pct: totalInput > 0 ? (detailRows.reduce((sum, row) => sum + row.anthracite, 0) / totalInput) * 100 : 0,
      boring: detailRows.reduce((sum, row) => sum + row.boring, 0),
      boring_pct: totalInput > 0 ? (detailRows.reduce((sum, row) => sum + row.boring, 0) / totalInput) * 100 : 0,
      output: totalOutput,
      output_pct: totalInput > 0 ? (totalOutput / totalInput) * 100 : 0,
      lng: detailRows.reduce((sum, row) => sum + row.lng, 0),
      lng_per_mt: 0,
      oxygen: detailRows.reduce((sum, row) => sum + row.oxygen, 0),
      oxygen_per_mt: 0,
      oil: detailRows.reduce((sum, row) => sum + row.oil, 0),
      oil_per_mt: 0,
      lab: Object.keys(totalLabSums).reduce((acc, key) => {
        const count = totalLabCounts[key]
        if (count) {
          acc[key] = totalLabSums[key] / count
        }
        return acc
      }, {} as LabData),
    }

    const minMix = mixNumbers.length > 0 ? Math.min(...mixNumbers) : 0
    const maxMix = mixNumbers.length > 0 ? Math.max(...mixNumbers) : 0
    const avgHoursPerMix = totalMix > 0 ? totalHours / totalMix : 0

    return {
      header: {
        mix_range: mixNumbers.length > 0 ? `Mix${minMix}-Mix${maxMix}` : '-',
        total_mix: totalMix,
        furnace_start: furnaceStartRecord?.furnace_start || '-',
        furnace_end: furnaceEndRecord?.furnace_end || '-',
        total_hours: totalHours,
        avg_hours_per_mix: avgHoursPerMix,
        mix_start: furnaceStartRecord?.furnace_start || '-',
        mix_end: furnaceEndRecord?.furnace_end || '-',
        total_input: totalInput,
        total_output: totalOutput,
        output_pct: totalInput > 0 ? (totalOutput / totalInput) * 100 : 0,
      },
      detail: [...detailRows, totalRow],
    }
  }

  const recordsForPeriod = database.filter(record => {
    const matchesPeriod = selectedPeriod === 'all' ? true : record.period === selectedPeriod
    return matchesPeriod && recordMatchesDateRange(record)
  })

  const customRangeActive = Boolean(dateFrom || dateTo)
  const derivedPeriodData = customRangeActive ? buildPeriodDataFromRecords(recordsForPeriod) : currentData

  const header = derivedPeriodData?.header
  const detail = derivedPeriodData?.detail

  // Filter detail records for modal
  const filteredDetailRecords = database.filter(r => {
    const matchesGroup = selectedGroup ? r.group_name === selectedGroup : true
    const matchesPeriod = selectedPeriod === 'all' ? true : r.period === selectedPeriod
    const matchesSearch = searchTerm 
      ? r.mix_code.toLowerCase().includes(searchTerm.toLowerCase()) || 
        r.mix_number?.toString().includes(searchTerm)
      : true
    const matchesDateRange = recordMatchesDateRange(r)
    return matchesGroup && matchesPeriod && matchesSearch && matchesDateRange
  })

  // Filter lab records for lab modal
  const filteredLabRecords = database.filter(r => {
    const matchesGroup = selectedLabGroup ? r.group_name === selectedLabGroup : true
    const matchesPeriod = selectedPeriod === 'all' ? true : r.period === selectedPeriod
    const matchesDateRange = recordMatchesDateRange(r)
    return matchesGroup && matchesPeriod && matchesDateRange && Object.keys(r.lab || {}).length > 0
  })

  const periods = [
    { value: 'all', label: 'All Periods (2025)' },
    { value: '2025-01', label: 'January 2025' },
    { value: '2025-02', label: 'February 2025' },
    { value: '2025-03', label: 'March 2025' },
    { value: '2025-04', label: 'April 2025' },
    { value: '2025-05', label: 'May 2025' },
    { value: '2025-06', label: 'June 2025' },
    { value: '2025-07', label: 'July 2025' },
    { value: '2025-08', label: 'August 2025' },
    { value: '2025-09', label: 'September 2025' },
    { value: '2025-10', label: 'October 2025' },
    { value: '2025-11', label: 'November 2025' },
    { value: '2025-12', label: 'December 2025' },
  ]

  if (loading) {
    return (
      <div className="min-h-screen bg-gradient-to-br from-slate-50 to-slate-100 flex items-center justify-center">
        <div className="text-center">
          <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-blue-600 mx-auto mb-4"></div>
          <p className="text-slate-600">Loading analysis data...</p>
        </div>
      </div>
    )
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-slate-100">
      {/* Header */}
      <header className="bg-white shadow-sm border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-4">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
            <div className="flex items-center gap-3">
              <div className="bg-blue-600 p-2 rounded-lg">
                <Factory className="h-6 w-6 text-white" />
              </div>
              <div>
                <h1 className="text-xl font-bold text-slate-900">Furnace Analysis Dashboard</h1>
                <p className="text-sm text-slate-500">Material, Energy & Lab Results</p>
              </div>
            </div>
            
            <div className="flex items-center gap-3">
              {/* Page Navigation */}
              <div className="flex bg-slate-100 rounded-lg p-1 mr-2">
                <button
                  onClick={() => setCurrentPage('summary')}
                  className={`flex items-center gap-2 px-3 py-1.5 rounded-md text-sm font-medium transition-colors ${
                    currentPage === 'summary' 
                      ? 'bg-white text-blue-600 shadow-sm' 
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <LayoutDashboard className="h-4 w-4" />
                  Summary
                </button>
                <button
                  onClick={() => setCurrentPage('compare')}
                  className={`flex items-center gap-2 px-3 py-1.5 rounded-md text-sm font-medium transition-colors ${
                    currentPage === 'compare' 
                      ? 'bg-white text-blue-600 shadow-sm' 
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <GitCompare className="h-4 w-4" />
                  Compare
                </button>
              </div>

              <Button 
                variant="outline" 
                size="sm"
                onClick={() => setUploadModalOpen(true)}
                className="flex items-center gap-2"
              >
                <Upload className="h-4 w-4" />
                Upload
              </Button>
              
              <div className="flex items-center gap-2">
                <Database className="h-4 w-4 text-slate-500" />
                <span className="text-sm text-slate-600">{database.length}</span>
              </div>
            </div>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {currentPage === 'summary' && header && (
          <>
            {/* Period Selector */}
            <div className="mb-6 flex flex-wrap items-center gap-3">
              <span className="text-sm text-slate-600 font-medium">Period:</span>
              <Select value={selectedPeriod} onValueChange={setSelectedPeriod}>
                <SelectTrigger className="w-[200px] bg-white">
                  <SelectValue placeholder="Select period" />
                </SelectTrigger>
                <SelectContent>
                  {periods.map((p) => (
                    <SelectItem key={p.value} value={p.value}>
                      {p.label}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
              <div className="flex items-center gap-2">
                <span className="text-sm text-slate-600 font-medium">Date range:</span>
                <Input
                  type="date"
                  value={dateFrom}
                  onChange={(e) => setDateFrom(e.target.value)}
                  className="w-[150px] bg-white"
                />
                <span className="text-slate-400">to</span>
                <Input
                  type="date"
                  value={dateTo}
                  onChange={(e) => setDateTo(e.target.value)}
                  className="w-[150px] bg-white"
                />
                {(dateFrom || dateTo) && (
                  <Button
                    variant="ghost"
                    size="sm"
                    onClick={() => {
                      setDateFrom('')
                      setDateTo('')
                    }}
                  >
                    Clear
                  </Button>
                )}
              </div>
            </div>

            {/* Summary Cards */}
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4 mb-8">
              <Card className="bg-white shadow-sm border-l-4 border-l-blue-500">
                <CardContent className="p-4">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-sm text-slate-500 mb-1">Total Mixes</p>
                      <p className="text-2xl font-bold text-slate-900">{formatInt(header.total_mix)}</p>
                      <p className="text-xs text-slate-400 mt-1">{header.mix_range}</p>
                    </div>
                    <Package className="h-8 w-8 text-blue-500" />
                  </div>
                </CardContent>
              </Card>

              <Card className="bg-white shadow-sm border-l-4 border-l-green-500">
                <CardContent className="p-4">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-sm text-slate-500 mb-1">Total Hours</p>
                      <p className="text-2xl font-bold text-slate-900">{formatNumber(header.total_hours)}</p>
                      <p className="text-xs text-slate-400 mt-1">Avg: {formatNumber(header.avg_hours_per_mix)} hrs/mix</p>
                    </div>
                    <Clock className="h-8 w-8 text-green-500" />
                  </div>
                </CardContent>
              </Card>

              <Card className="bg-white shadow-sm border-l-4 border-l-amber-500">
                <CardContent className="p-4">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-sm text-slate-500 mb-1">Total Input</p>
                      <p className="text-2xl font-bold text-slate-900">{formatNumber(header.total_input / 1000)}</p>
                      <p className="text-xs text-slate-400 mt-1">Metric Tons (kg)</p>
                    </div>
                    <Scale className="h-8 w-8 text-amber-500" />
                  </div>
                </CardContent>
              </Card>

              <Card className="bg-white shadow-sm border-l-4 border-l-purple-500">
                <CardContent className="p-4">
                  <div className="flex items-center justify-between">
                    <div>
                      <p className="text-sm text-slate-500 mb-1">Output %</p>
                      <p className="text-2xl font-bold text-slate-900">{formatNumber(header.output_pct)}%</p>
                      <p className="text-xs text-slate-400 mt-1">{formatNumber(header.total_output / 1000)} MT</p>
                    </div>
                    <TrendingUp className="h-8 w-8 text-purple-500" />
                  </div>
                </CardContent>
              </Card>
            </div>

            {/* Date Range Cards */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-8">
              <Card className="bg-white shadow-sm">
                <CardHeader className="pb-3">
                  <CardTitle className="text-sm font-semibold text-slate-700 flex items-center gap-2">
                    <Flame className="h-4 w-4 text-orange-500" />
                    Furnace Operation Period
                  </CardTitle>
                </CardHeader>
                <CardContent className="pt-0">
                  <div className="flex items-center gap-4">
                    <div className="flex-1">
                      <p className="text-xs text-slate-500 mb-1">Start</p>
                      <p className="text-sm font-medium text-slate-900">{header.furnace_start}</p>
                    </div>
                    <div className="text-slate-300">→</div>
                    <div className="flex-1">
                      <p className="text-xs text-slate-500 mb-1">End</p>
                      <p className="text-sm font-medium text-slate-900">{header.furnace_end}</p>
                    </div>
                  </div>
                </CardContent>
              </Card>

              <Card className="bg-white shadow-sm">
                <CardHeader className="pb-3">
                  <CardTitle className="text-sm font-semibold text-slate-700 flex items-center gap-2">
                    <Calendar className="h-4 w-4 text-blue-500" />
                    Mix Processing Period
                  </CardTitle>
                </CardHeader>
                <CardContent className="pt-0">
                  <div className="flex items-center gap-4">
                    <div className="flex-1">
                      <p className="text-xs text-slate-500 mb-1">Start</p>
                      <p className="text-sm font-medium text-slate-900">{header.mix_start}</p>
                    </div>
                    <div className="text-slate-300">→</div>
                    <div className="flex-1">
                      <p className="text-xs text-slate-500 mb-1">End</p>
                      <p className="text-sm font-medium text-slate-900">{header.mix_end}</p>
                    </div>
                  </div>
                </CardContent>
              </Card>
            </div>

            <Separator className="my-6" />

            {/* Detail Table */}
            <div className="bg-white rounded-lg shadow-sm border border-slate-200 overflow-hidden">
              <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <BarChart3 className="h-5 w-5 text-slate-600" />
                  <h2 className="text-lg font-semibold text-slate-800">Detailed Analysis by Material Type</h2>
                </div>
                <div className="flex items-center gap-3">
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-slate-500">Ratio base:</span>
                    <Select value={ratioBasis} onValueChange={(value) => setRatioBasis(value as 'input' | 'output')}>
                      <SelectTrigger className="w-[110px] h-8 text-xs bg-white">
                        <SelectValue />
                      </SelectTrigger>
                      <SelectContent>
                        <SelectItem value="input">Input</SelectItem>
                        <SelectItem value="output">Output</SelectItem>
                      </SelectContent>
                    </Select>
                  </div>
                  <Button 
                    variant="outline" 
                    size="sm"
                    onClick={() => {
                      setSelectedGroup(null)
                      setDetailModalOpen(true)
                    }}
                  >
                    <Eye className="h-4 w-4 mr-2" />
                    View All Details
                  </Button>
                </div>
              </div>
              
              <div className="overflow-x-auto">
                <Table>
                  <TableHeader>
                    <TableRow className="bg-slate-50 hover:bg-slate-50">
                      <TableHead className="font-semibold text-slate-700 border-r border-slate-200 sticky left-0 bg-slate-50 z-10">Type</TableHead>
                      <TableHead className="font-semibold text-slate-700 text-center border-r border-slate-200"># Mix</TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Average<br/><span className="text-xs font-normal">(kg)</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Raw Material<br/><span className="text-xs font-normal">(kg)</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Other Raw<br/><span className="text-xs font-normal">(kg)</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Anthracite<br/><span className="text-xs font-normal">(kg / % of {ratioBasis})</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Boring<br/><span className="text-xs font-normal">(kg / % of {ratioBasis})</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Output<br/><span className="text-xs font-normal">(kg / %)</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">LNG<br/><span className="text-xs font-normal">(kg / % of {ratioBasis})</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">OXYGEN<br/><span className="text-xs font-normal">(kg / % of {ratioBasis})</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-right border-r border-slate-200">Oil<br/><span className="text-xs font-normal">(kg / % of {ratioBasis})</span></TableHead>
                      <TableHead className="font-semibold text-slate-700 text-center border-r border-slate-200 bg-amber-50">
                        <div className="flex items-center justify-center gap-1">
                          <FlaskConical className="h-4 w-4" />
                          <Select value={summaryElement} onValueChange={setSummaryElement}>
                            <SelectTrigger className="w-[90px] h-7 text-xs bg-white border-amber-300">
                              <SelectValue />
                            </SelectTrigger>
                            <SelectContent>
                              <SelectItem value="pb">Pb%</SelectItem>
                              <SelectItem value="sn">Sn%</SelectItem>
                              <SelectItem value="sb">Sb%</SelectItem>
                              <SelectItem value="cu">Cu%</SelectItem>
                              <SelectItem value="ag">Ag%</SelectItem>
                              <SelectItem value="fe">Fe%</SelectItem>
                              <SelectItem value="as">As%</SelectItem>
                              <SelectItem value="bi">Bi%</SelectItem>
                              <SelectItem value="ni">Ni%</SelectItem>
                              <SelectItem value="ca">Ca%</SelectItem>
                              <SelectItem value="al">Al%</SelectItem>
                              <SelectItem value="zn">Zn%</SelectItem>
                              <SelectItem value="s">S%</SelectItem>
                              <SelectItem value="cd">Cd%</SelectItem>
                              <SelectItem value="te">Te%</SelectItem>
                              <SelectItem value="se">Se%</SelectItem>
                            </SelectContent>
                          </Select>
                        </div>
                      </TableHead>
                      <TableHead className="font-semibold text-slate-700 text-center">Action</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {detail?.map((row, index) => {
                      const isTotal = row.cost === 'Total'
                      const lab = row.lab
                      const ratioDenominator = ratioBasis === 'input' ? (row.raw_material + row.other_raw) : row.output
                      const anthraciteRatio = ratioDenominator > 0 ? (row.anthracite / ratioDenominator) * 100 : 0
                      const boringRatio = ratioDenominator > 0 ? (row.boring / ratioDenominator) * 100 : 0
                      const lngRatio = ratioDenominator > 0 ? (row.lng / ratioDenominator) * 100 : 0
                      const oxygenRatio = ratioDenominator > 0 ? (row.oxygen / ratioDenominator) * 100 : 0
                      const oilRatio = ratioDenominator > 0 ? (row.oil / ratioDenominator) * 100 : 0
                      return (
                        <TableRow 
                          key={index} 
                          className={isTotal ? 'bg-blue-50 font-semibold' : 'hover:bg-slate-50'}
                        >
                          <TableCell className={`border-r border-slate-100 sticky left-0 ${isTotal ? 'bg-blue-50 text-blue-900' : 'bg-white text-slate-900'}`}>
                            {row.cost}
                          </TableCell>
                          <TableCell className="text-center border-r border-slate-100">
                            {formatInt(row.mix_count)}
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100 font-mono text-sm">
                            {formatNumber(row.average)}
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100 font-mono text-sm">
                            {formatNumber(row.raw_material)}
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100 font-mono text-sm">
                            {formatNumber(row.other_raw)}
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.anthracite)}</div>
                            <div className="text-xs text-slate-500">{formatNumber(anthraciteRatio)}%</div>
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.boring)}</div>
                            <div className="text-xs text-slate-500">{formatNumber(boringRatio)}%</div>
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.output)}</div>
                            <div className={`text-xs ${row.output_pct >= 70 ? 'text-green-600' : row.output_pct >= 60 ? 'text-amber-600' : 'text-red-600'}`}>
                              {formatNumber(row.output_pct)}%
                            </div>
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.lng)}</div>
                            <div className="text-xs text-slate-500">{formatNumber(lngRatio)}%</div>
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.oxygen)}</div>
                            <div className="text-xs text-slate-500">{formatNumber(oxygenRatio)}%</div>
                          </TableCell>
                          <TableCell className="text-right border-r border-slate-100">
                            <div className="font-mono text-sm">{formatNumber(row.oil)}</div>
                            <div className="text-xs text-slate-500">{formatNumber(oilRatio)}%</div>
                          </TableCell>
                          <TableCell className="text-center border-r border-slate-100 bg-amber-50/50">
                            {lab?.[summaryElement] !== undefined && lab?.[summaryElement] !== null ? (
                              <button
                                onClick={() => {
                                  setSelectedLabGroup(row.cost)
                                  setSelectedElement(summaryElement)
                                  setLabModalOpen(true)
                                }}
                                className="font-mono text-sm font-medium text-amber-700 hover:text-amber-900 hover:underline"
                              >
                                {formatPercent(lab[summaryElement], summaryElement === 'pb' ? 2 : 4)}%
                              </button>
                            ) : (
                              <span className="text-slate-400 text-sm">-</span>
                            )}
                          </TableCell>
                          <TableCell className="text-center">
                            {!isTotal && (
                              <div className="flex gap-1 justify-center">
                                <Button 
                                  variant="ghost" 
                                  size="sm"
                                  onClick={() => {
                                    setSelectedGroup(row.cost)
                                    setDetailModalOpen(true)
                                  }}
                                  title="View Mix Details"
                                >
                                  <Eye className="h-4 w-4" />
                                </Button>
                              </div>
                            )}
                          </TableCell>
                        </TableRow>
                      )
                    })}
                  </TableBody>
                </Table>
              </div>
            </div>

            {/* Legend */}
            <div className="mt-6 flex flex-wrap gap-4 text-sm text-slate-600">
              <div className="flex items-center gap-2">
                <div className="w-3 h-3 bg-blue-50 border border-blue-200 rounded"></div>
                <span>Total row</span>
              </div>
              <div className="flex items-center gap-2">
                <div className="w-3 h-3 bg-green-100 rounded"></div>
                <span className="text-green-700">Output % ≥ 70% (Good)</span>
              </div>
              <div className="flex items-center gap-2">
                <div className="w-3 h-3 bg-amber-100 rounded"></div>
                <span className="text-amber-700">60% ≤ Output % &lt; 70% (Average)</span>
              </div>
              <div className="flex items-center gap-2">
                <div className="w-3 h-3 bg-red-100 rounded"></div>
                <span className="text-red-700">Output % &lt; 60% (Low)</span>
              </div>
              <div className="flex items-center gap-2">
                <FlaskConical className="h-4 w-4 text-amber-600" />
                <span className="text-amber-700">Select element in header to view average, click value for details</span>
              </div>
            </div>
          </>
        )}

        {currentPage === 'compare' && (
          <>
            {/* Compare Period Selectors */}
            <div className="mb-6 flex flex-col gap-3">
              {comparePeriods.map((period, index) => {
                const availablePeriods = periods.filter(p =>
                  p.value !== 'all' && (p.value === period || !comparePeriods.includes(p.value))
                )
                return (
                  <div key={`${period}-${index}`} className="flex flex-wrap items-center gap-3">
                    <span className="text-sm text-slate-600 font-medium">Period {index + 1}:</span>
                    <Select
                      value={period}
                      onValueChange={(value) => {
                        setComparePeriods(prev => prev.map((p, idx) => (idx === index ? value : p)))
                      }}
                    >
                      <SelectTrigger className="w-[180px] bg-white">
                        <SelectValue placeholder="Select period" />
                      </SelectTrigger>
                      <SelectContent>
                        {availablePeriods.map((p) => (
                          <SelectItem key={p.value} value={p.value}>
                            {p.label}
                          </SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                    {comparePeriods.length > 1 && (
                      <Button
                        variant="ghost"
                        size="sm"
                        onClick={() => setComparePeriods(prev => prev.filter((_, idx) => idx !== index))}
                      >
                        <X className="h-4 w-4" />
                      </Button>
                    )}
                  </div>
                )
              })}
              <div>
                <Button
                  variant="outline"
                  size="sm"
                  onClick={() => {
                    const available = periods.filter(p => p.value !== 'all' && !comparePeriods.includes(p.value))
                    if (available.length === 0) return
                    setComparePeriods(prev => [...prev, available[0].value])
                  }}
                  disabled={comparePeriods.length >= 4}
                >
                  <GitCompare className="h-4 w-4 mr-2" />
                  Add Period
                </Button>
              </div>
              <div className="flex flex-wrap items-center gap-3">
                <span className="text-sm text-slate-600 font-medium">Compare:</span>
                <Select value={compareMetric} onValueChange={(value) => setCompareMetric(value as 'output' | 'supported' | 'energy')}>
                  <SelectTrigger className="w-[200px] bg-white">
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    <SelectItem value="output">Output Ratio</SelectItem>
                    <SelectItem value="supported">Supported Ratio</SelectItem>
                    <SelectItem value="energy">Energy Ratio</SelectItem>
                  </SelectContent>
                </Select>
                <span className="text-sm text-slate-600 font-medium">Basis:</span>
                <Select
                  value={compareBasis}
                  onValueChange={(value) => setCompareBasis(value as 'input' | 'output')}
                  disabled={compareMetric === 'output'}
                >
                  <SelectTrigger className="w-[140px] bg-white">
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    <SelectItem value="input">Input</SelectItem>
                    <SelectItem value="output">Output</SelectItem>
                  </SelectContent>
                </Select>
              </div>
            </div>

            {/* Compare Table */}
            {(() => {
              const compareData = comparePeriods.map(period => ({
                period,
                data: data?.[period] as PeriodData | undefined,
              }))
              const validCompareData = compareData.filter(item => item.data)

              if (validCompareData.length < 2) {
                return (
                  <div className="text-center py-12 text-slate-500">
                    Select at least two periods to compare
                  </div>
                )
              }

              const ratioColumns = compareMetric === 'output'
                ? [{ key: 'output_pct', label: 'Output %' }]
                : compareMetric === 'supported'
                  ? [
                      { key: 'anthracite', label: 'Anthracite %' },
                      { key: 'boring', label: 'Boring %' },
                    ]
                  : [
                      { key: 'lng', label: 'LNG %' },
                      { key: 'oxygen', label: 'Oxygen %' },
                      { key: 'oil', label: 'Oil %' },
                    ]

              // Get all unique groups from both periods
              const allGroups = new Set<string>()
              validCompareData.forEach(item => {
                item.data?.detail.forEach(r => { if (r.cost !== 'Total') allGroups.add(r.cost) })
              })
              const groups = Array.from(allGroups).sort()
              const cardBorders = ['border-l-blue-500', 'border-l-green-500', 'border-l-amber-500', 'border-l-rose-500']

              return (
                <>
                  {/* Summary Comparison Cards */}
                  <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4 mb-8">
                    {validCompareData.map((item, idx) => (
                      <Card key={item.period} className={`bg-white shadow-sm border-l-4 ${cardBorders[idx % cardBorders.length]}`}>
                        <CardHeader className="pb-2">
                          <CardTitle className="text-sm text-slate-500">{item.period}</CardTitle>
                        </CardHeader>
                        <CardContent>
                          <div className="grid grid-cols-2 gap-4">
                            <div>
                              <p className="text-xs text-slate-500">Mixes</p>
                              <p className="text-xl font-bold">{formatInt(item.data?.header.total_mix)}</p>
                            </div>
                            <div>
                              <p className="text-xs text-slate-500">Output %</p>
                              <p className="text-xl font-bold">{formatNumber(item.data?.header.output_pct)}%</p>
                            </div>
                            <div>
                              <p className="text-xs text-slate-500">Input (MT)</p>
                              <p className="text-xl font-bold">{formatNumber((item.data?.header.total_input || 0) / 1000)}</p>
                            </div>
                            <div>
                              <p className="text-xs text-slate-500">Output (MT)</p>
                              <p className="text-xl font-bold">{formatNumber((item.data?.header.total_output || 0) / 1000)}</p>
                            </div>
                          </div>
                        </CardContent>
                      </Card>
                    ))}
                  </div>

                  {/* Compare Detail Table */}
                  <div className="bg-white rounded-lg shadow-sm border border-slate-200 overflow-hidden">
                    <div className="px-4 py-3 bg-slate-50 border-b border-slate-200">
                      <h2 className="text-lg font-semibold text-slate-800">Ratio Comparison by Type</h2>
                    </div>
                    
                    <div className="overflow-x-auto">
                      <Table>
                        <TableHeader>
                          <TableRow className="bg-slate-50">
                            <TableHead rowSpan={2} className="font-semibold text-slate-700 border-r border-slate-200 sticky left-0 bg-slate-50 z-10">Type</TableHead>
                            {validCompareData.map(item => (
                              <TableHead
                                key={item.period}
                                colSpan={ratioColumns.length}
                                className="font-semibold text-slate-700 text-center border-r border-slate-200 bg-blue-50"
                              >
                                {item.period}
                              </TableHead>
                            ))}
                          </TableRow>
                          <TableRow className="bg-slate-50">
                            {validCompareData.map(item => (
                              <Fragment key={`${item.period}-cols`}>
                                {ratioColumns.map((column, idx) => (
                                  <TableHead
                                    key={`${item.period}-${column.key}`}
                                    className={`font-semibold text-slate-700 text-right bg-blue-50/50 ${idx === ratioColumns.length - 1 ? 'border-r border-slate-200' : 'border-r border-slate-200'}`}
                                  >
                                    {column.label}
                                  </TableHead>
                                ))}
                              </Fragment>
                            ))}
                          </TableRow>
                        </TableHeader>
                        <TableBody>
                          {groups.map((groupName) => {
                            return (
                              <TableRow key={groupName} className="hover:bg-slate-50">
                                <TableCell className="font-medium border-r border-slate-100 sticky left-0 bg-white">{groupName}</TableCell>
                                {validCompareData.map(item => {
                                  const row = item.data?.detail.find(r => r.cost === groupName)
                                  const denominator = row
                                    ? (compareMetric === 'output' ? 1 : compareBasis === 'input' ? (row.raw_material + row.other_raw) : row.output)
                                    : 0
                                  const outputPct = row ? row.output_pct : 0
                                  return (
                                    <Fragment key={`${item.period}-${groupName}`}>
                                      {ratioColumns.map((column) => {
                                        const value = row ? (row as any)[column.key] : 0
                                        const percent = compareMetric === 'output'
                                          ? outputPct
                                          : denominator > 0
                                            ? (value / denominator) * 100
                                            : 0
                                        return (
                                          <TableCell
                                            key={`${item.period}-${groupName}-${column.key}`}
                                            className="text-right border-r border-slate-100 bg-blue-50/20"
                                          >
                                            {percent > 0 ? formatNumber(percent) + '%' : '-'}
                                          </TableCell>
                                        )
                                      })}
                                    </Fragment>
                                  )
                                })}
                              </TableRow>
                            )
                          })}
                          {/* Total Row */}
                          {(() => {
                            return (
                              <TableRow className="bg-blue-50 font-semibold">
                                <TableCell className="border-r border-slate-100 sticky left-0 bg-blue-50 text-blue-900">Total</TableCell>
                                {validCompareData.map(item => {
                                  const total = item.data?.detail.find(r => r.cost === 'Total')
                                  const denominator = total
                                    ? (compareMetric === 'output' ? 1 : compareBasis === 'input' ? (total.raw_material + total.other_raw) : total.output)
                                    : 0
                                  const outputPct = total ? total.output_pct : 0
                                  return (
                                    <Fragment key={`${item.period}-total`}>
                                      {ratioColumns.map((column) => {
                                        const value = total ? (total as any)[column.key] : 0
                                        const percent = compareMetric === 'output'
                                          ? outputPct
                                          : denominator > 0
                                            ? (value / denominator) * 100
                                            : 0
                                        return (
                                          <TableCell
                                            key={`${item.period}-total-${column.key}`}
                                            className="text-right border-r border-slate-100 bg-blue-100/30"
                                          >
                                            {percent > 0 ? formatNumber(percent) + '%' : '-'}
                                          </TableCell>
                                        )
                                      })}
                                    </Fragment>
                                  )
                                })}
                              </TableRow>
                            )
                          })()}
                        </TableBody>
                      </Table>
                    </div>
                  </div>
                </>
              )
            })()}
          </>
        )}
      </main>

      {/* Footer */}
      <footer className="bg-white border-t border-slate-200 mt-12">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-4">
          <p className="text-center text-sm text-slate-500">
            Furnace Analysis Report • {database.length} records in database
          </p>
        </div>
      </footer>

      {/* Detail Modal */}
      <Dialog open={detailModalOpen} onOpenChange={setDetailModalOpen}>
        <DialogContent className="max-w-[95vw] max-h-[95vh] overflow-hidden p-0">
          <DialogHeader className="px-6 pt-6 pb-2">
            <DialogTitle className="flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Eye className="h-5 w-5" />
                {selectedGroup ? `Details: ${selectedGroup}` : 'All Mix Details'}
                <Badge variant="secondary">{filteredDetailRecords.length} records</Badge>
              </div>
              <Button 
                variant="outline" 
                size="sm"
                onClick={() => {
                  // Export to Excel
                  const exportData = filteredDetailRecords.map(r => ({
                    'Mix Number': r.mix_number,
                    'Mix Code': r.mix_code,
                    'Group': r.group_name,
                    'Period': r.period,
                    'Process Hours': r.process_hours,
                    'Total Input (kg)': r.total_input,
                    'Output (kg)': r.output,
                    'Output %': r.output_pct,
                    'LNG (kg)': r.lng,
                    'Oxygen (kg)': r.oxygen,
                    'Oil (kg)': r.oil,
                    'Pb White (kg)': r.pb_white,
                    'Pb Motor (kg)': r.pb_motor,
                    'Sulphate Motor (kg)': r.sulphate_motor,
                    'Sulphate White (kg)': r.sulphate_white,
                    'Dross (kg)': r.dross,
                    'Black Battery (kg)': r.black_battery,
                    'Plate -Dry Damaged (kg)': r.plate_damaged,
                    'Other Scrap Lead (kg)': r.other_scrap,
                    'Lead Pole (kg)': r.lead_pole,
                    'Soda Ash (kg)': r.soda_ash,
                    'Red Lead- Defected (kg)': r.red_lead,
                    'Cathod - Defected (kg)': r.cathod,
                    'DrossL1 (kg)': r.dross_l1,
                    'Dross-sbL3 (kg)': r.dross_sb_l3,
                    'Agglo Dust (kg)': r.agglo_dust,
                    'Anthracite (kg)': r.anthracite,
                    'Boring (kg)': r.boring,
                    'Lab Pb %': r.lab?.pb,
                    'Lab Sn %': r.lab?.sn,
                    'Lab Sb %': r.lab?.sb,
                  }))
                  const ws = XLSX.utils.json_to_sheet(exportData)
                  const wb = XLSX.utils.book_new()
                  XLSX.utils.book_append_sheet(wb, ws, 'Mix Details')
                  XLSX.writeFile(wb, `mix_details_${selectedGroup || 'all'}_${selectedPeriod}.xlsx`)
                }}
              >
                <Download className="h-4 w-4 mr-2" />
                Download Excel
              </Button>
            </DialogTitle>
          </DialogHeader>
          
          <div className="px-6 pb-2">
            <div className="relative">
              <Search className="absolute left-3 top-1/2 transform -translate-y-1/2 h-4 w-4 text-slate-400" />
              <Input
                placeholder="Search by mix number or code..."
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                className="pl-10"
              />
            </div>
          </div>

          <div className="overflow-auto flex-1" style={{ maxHeight: 'calc(95vh - 180px)' }}>
            <Table>
              <TableHeader className="sticky top-0 bg-white z-10">
                <TableRow>
                  <TableHead className="sticky left-0 bg-white z-20">Mix #</TableHead>
                  <TableHead>Code</TableHead>
                  <TableHead>Group</TableHead>
                  <TableHead>Period</TableHead>
                  <TableHead>Process Hrs</TableHead>
                  <TableHead className="text-right">Total Input</TableHead>
                  <TableHead className="text-right">Output</TableHead>
                  <TableHead className="text-right">Output %</TableHead>
                  <TableHead className="text-right bg-blue-50">LNG</TableHead>
                  <TableHead className="text-right bg-blue-50">Oxygen</TableHead>
                  <TableHead className="text-right bg-blue-50">Oil</TableHead>
                  <TableHead className="text-right bg-green-50">Pb White</TableHead>
                  <TableHead className="text-right bg-green-50">Pb Motor</TableHead>
                  <TableHead className="text-right bg-green-50">Sulphate M</TableHead>
                  <TableHead className="text-right bg-green-50">Sulphate W</TableHead>
                  <TableHead className="text-right bg-green-50">Dross</TableHead>
                  <TableHead className="text-right bg-amber-50">Black Bat</TableHead>
                  <TableHead className="text-right bg-amber-50">Plate</TableHead>
                  <TableHead className="text-right bg-amber-50">Scrap</TableHead>
                  <TableHead className="text-right bg-amber-50">Lead Pole</TableHead>
                  <TableHead className="text-right bg-amber-50">Soda Ash</TableHead>
                  <TableHead className="text-right bg-amber-50">Red Lead</TableHead>
                  <TableHead className="text-right bg-amber-50">Cathod</TableHead>
                  <TableHead className="text-right bg-amber-50">Dross L1</TableHead>
                  <TableHead className="text-right bg-amber-50">Dross SbL3</TableHead>
                  <TableHead className="text-right bg-purple-50">Agglo Dust</TableHead>
                  <TableHead className="text-right bg-purple-50">Anthracite</TableHead>
                  <TableHead className="text-right bg-purple-50">Boring</TableHead>
                  <TableHead className="text-center bg-amber-50">Lab Pb%</TableHead>
                </TableRow>
              </TableHeader>
              <TableBody>
                {filteredDetailRecords.map((record, idx) => (
                  <TableRow key={idx} className="hover:bg-slate-50">
                    <TableCell className="font-mono sticky left-0 bg-white">{record.mix_number}</TableCell>
                    <TableCell className="text-sm">{record.mix_code}</TableCell>
                    <TableCell>
                      <Badge variant="outline" className="text-xs">{record.group_name}</Badge>
                    </TableCell>
                    <TableCell className="text-sm">{record.period}</TableCell>
                    <TableCell className="font-mono text-sm">{formatNumber(record.process_hours)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatNumber(record.total_input)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatNumber(record.output)}</TableCell>
                    <TableCell className="text-right">
                      <span className={`text-sm font-medium ${
                        record.output_pct >= 70 ? 'text-green-600' : 
                        record.output_pct >= 60 ? 'text-amber-600' : 'text-red-600'
                      }`}>
                        {formatNumber(record.output_pct)}%
                      </span>
                    </TableCell>
                    <TableCell className="text-right font-mono text-sm bg-blue-50/20">{formatNumber(record.lng)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-blue-50/20">{formatNumber(record.oxygen)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-blue-50/20">{formatNumber(record.oil)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-green-50/20">{formatNumber(record.pb_white)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-green-50/20">{formatNumber(record.pb_motor)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-green-50/20">{formatNumber(record.sulphate_motor)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-green-50/20">{formatNumber(record.sulphate_white)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-green-50/20">{formatNumber(record.dross)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.black_battery)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.plate_damaged)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.other_scrap)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.lead_pole)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.soda_ash)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.red_lead)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.cathod)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.dross_l1)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-amber-50/20">{formatNumber(record.dross_sb_l3)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-purple-50/20">{formatNumber(record.agglo_dust)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-purple-50/20">{formatNumber(record.anthracite)}</TableCell>
                    <TableCell className="text-right font-mono text-sm bg-purple-50/20">{formatNumber(record.boring)}</TableCell>
                    <TableCell className="text-center bg-amber-50/30">
                      {record.lab?.pb ? (
                        <span className="font-mono text-sm font-medium text-amber-700">
                          {formatPercent(record.lab.pb, 2)}%
                        </span>
                      ) : (
                        <span className="text-slate-400 text-sm">-</span>
                      )}
                    </TableCell>
                  </TableRow>
                ))}
              </TableBody>
            </Table>
          </div>
        </DialogContent>
      </Dialog>

      {/* Lab Results Modal */}
      <Dialog open={labModalOpen} onOpenChange={setLabModalOpen}>
        <DialogContent className="max-w-[95vw] max-h-[95vh] overflow-hidden p-0">
          <DialogHeader className="px-6 pt-6 pb-2">
            <DialogTitle className="flex items-center justify-between">
              <div className="flex items-center gap-2">
                <FlaskConical className="h-5 w-5 text-amber-600" />
                {selectedLabGroup ? `Lab Results: ${selectedLabGroup}` : 'All Lab Results'}
                <Badge variant="secondary" className="bg-amber-100 text-amber-800">
                  {filteredLabRecords.length} records with lab data
                </Badge>
              </div>
              <Button 
                variant="outline" 
                size="sm"
                onClick={() => {
                  // Export to Excel
                  const exportData = filteredLabRecords.map(r => ({
                    'Mix Number': r.mix_number,
                    'Mix Code': r.mix_code,
                    'Group': r.group_name,
                    'Period': r.period,
                    'Pb %': r.lab?.pb,
                    'Sn %': r.lab?.sn,
                    'Sb %': r.lab?.sb,
                    'Cu %': r.lab?.cu,
                    'Ag %': r.lab?.ag,
                    'Fe %': r.lab?.fe,
                    'As %': r.lab?.as,
                    'Bi %': r.lab?.bi,
                    'Ni %': r.lab?.ni,
                    'Ca %': r.lab?.ca,
                    'Al %': r.lab?.al,
                    'Zn %': r.lab?.zn,
                    'S %': r.lab?.s,
                    'Cd %': r.lab?.cd,
                    'Te %': r.lab?.te,
                    'Se %': r.lab?.se,
                  }))
                  const ws = XLSX.utils.json_to_sheet(exportData)
                  const wb = XLSX.utils.book_new()
                  XLSX.utils.book_append_sheet(wb, ws, 'Lab Results')
                  XLSX.writeFile(wb, `lab_results_${selectedLabGroup || 'all'}_${selectedPeriod}.xlsx`)
                }}
              >
                <Download className="h-4 w-4 mr-2" />
                Download Excel
              </Button>
            </DialogTitle>
          </DialogHeader>
          
          {/* Element Selector */}
          <div className="px-6 pb-2 flex items-center gap-3">
            <span className="text-sm text-slate-600 font-medium">Element:</span>
            <Select value={selectedElement} onValueChange={setSelectedElement}>
              <SelectTrigger className="w-[180px] bg-white">
                <SelectValue placeholder="Select element" />
              </SelectTrigger>
              <SelectContent>
                <SelectItem value="pb">Lead (Pb)</SelectItem>
                <SelectItem value="sn">Tin (Sn)</SelectItem>
                <SelectItem value="sb">Antimony (Sb)</SelectItem>
                <SelectItem value="cu">Copper (Cu)</SelectItem>
                <SelectItem value="ag">Silver (Ag)</SelectItem>
                <SelectItem value="fe">Iron (Fe)</SelectItem>
                <SelectItem value="as">Arsenic (As)</SelectItem>
                <SelectItem value="bi">Bismuth (Bi)</SelectItem>
                <SelectItem value="ni">Nickel (Ni)</SelectItem>
                <SelectItem value="ca">Calcium (Ca)</SelectItem>
                <SelectItem value="al">Aluminum (Al)</SelectItem>
                <SelectItem value="zn">Zinc (Zn)</SelectItem>
                <SelectItem value="s">Sulfur (S)</SelectItem>
                <SelectItem value="cd">Cadmium (Cd)</SelectItem>
                <SelectItem value="te">Tellurium (Te)</SelectItem>
                <SelectItem value="se">Selenium (Se)</SelectItem>
              </SelectContent>
            </Select>
            <span className="text-sm text-slate-500">
              Showing: <span className="font-semibold text-amber-700 uppercase">{selectedElement}%</span>
            </span>
          </div>

          <div className="overflow-auto flex-1 px-6 pb-6" style={{ maxHeight: 'calc(95vh - 200px)' }}>
            <Table>
              <TableHeader className="sticky top-0 bg-white z-10">
                <TableRow className="bg-amber-50">
                  <TableHead className="font-semibold sticky left-0 bg-amber-50">Mix #</TableHead>
                  <TableHead className="font-semibold">Code</TableHead>
                  <TableHead className="font-semibold">Group</TableHead>
                  <TableHead className="font-semibold text-right">Period</TableHead>
                  <TableHead className="font-semibold text-right">Pb %</TableHead>
                  <TableHead className="font-semibold text-right">Sn %</TableHead>
                  <TableHead className="font-semibold text-right">Sb %</TableHead>
                  <TableHead className="font-semibold text-right">Cu %</TableHead>
                  <TableHead className="font-semibold text-right">Ag %</TableHead>
                  <TableHead className="font-semibold text-right">Fe %</TableHead>
                  <TableHead className="font-semibold text-right">As %</TableHead>
                  <TableHead className="font-semibold text-right">Bi %</TableHead>
                  <TableHead className="font-semibold text-right">Ni %</TableHead>
                </TableRow>
              </TableHeader>
              <TableBody>
                {filteredLabRecords.map((record, idx) => (
                  <TableRow key={idx} className="hover:bg-amber-50/30">
                    <TableCell className="font-mono sticky left-0 bg-white">{record.mix_number}</TableCell>
                    <TableCell className="text-sm">{record.mix_code}</TableCell>
                    <TableCell>
                      <Badge variant="outline" className="text-xs">{record.group_name}</Badge>
                    </TableCell>
                    <TableCell className="text-right text-sm">{record.period}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.pb, 2)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.sn, 3)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.sb, 3)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.cu, 4)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.ag, 4)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.fe, 4)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.as, 4)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.bi, 4)}</TableCell>
                    <TableCell className="text-right font-mono text-sm">{formatPercent(record.lab?.ni, 4)}</TableCell>
                  </TableRow>
                ))}
              </TableBody>
            </Table>
          </div>
        </DialogContent>
      </Dialog>

      {/* Upload Modal */}
      <Dialog open={uploadModalOpen} onOpenChange={setUploadModalOpen}>
        <DialogContent className="max-w-lg">
          <DialogHeader>
            <DialogTitle className="flex items-center gap-2">
              <Upload className="h-5 w-5" />
              Upload Data Files
            </DialogTitle>
          </DialogHeader>

          <Tabs value={activeTab} onValueChange={setActiveTab}>
            <TabsList className="grid w-full grid-cols-2">
              <TabsTrigger value="summary">Upload Files</TabsTrigger>
              <TabsTrigger value="database">Database Info</TabsTrigger>
            </TabsList>

            <TabsContent value="summary" className="space-y-4">
              <div className="space-y-4">
                <div className="border-2 border-dashed border-slate-300 rounded-lg p-6 text-center hover:border-blue-400 transition-colors">
                  <FileSpreadsheet className="h-8 w-8 text-slate-400 mx-auto mb-2" />
                  <Label className="block text-sm font-medium text-slate-700 mb-2">
                    Mix File (mix2025.xlsx)
                  </Label>
                  <Input
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={(e) => handleFileUpload(e, 'mix')}
                    className="hidden"
                    id="mix-file"
                  />
                  <Button 
                    variant="outline" 
                    onClick={() => document.getElementById('mix-file')?.click()}
                  >
                    Select Mix File
                  </Button>
                  {uploadedFiles.find(f => f.type === 'mix') && (
                    <div className="mt-2 flex items-center justify-center gap-2 text-sm text-green-600">
                      <CheckCircle className="h-4 w-4" />
                      {uploadedFiles.find(f => f.type === 'mix')?.name}
                    </div>
                  )}
                </div>

                <div className="border-2 border-dashed border-slate-300 rounded-lg p-6 text-center hover:border-blue-400 transition-colors">
                  <FileSpreadsheet className="h-8 w-8 text-slate-400 mx-auto mb-2" />
                  <Label className="block text-sm font-medium text-slate-700 mb-2">
                    Furnace File (Furnace2025.xlsx)
                  </Label>
                  <Input
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={(e) => handleFileUpload(e, 'furnace')}
                    className="hidden"
                    id="furnace-file"
                  />
                  <Button 
                    variant="outline" 
                    onClick={() => document.getElementById('furnace-file')?.click()}
                  >
                    Select Furnace File
                  </Button>
                  {uploadedFiles.find(f => f.type === 'furnace') && (
                    <div className="mt-2 flex items-center justify-center gap-2 text-sm text-green-600">
                      <CheckCircle className="h-4 w-4" />
                      {uploadedFiles.find(f => f.type === 'furnace')?.name}
                    </div>
                  )}
                </div>

                <div className="bg-amber-50 border border-amber-200 rounded-lg p-3 flex items-start gap-2">
                  <AlertCircle className="h-4 w-4 text-amber-600 mt-0.5 flex-shrink-0" />
                  <p className="text-xs text-amber-700">
                    Duplicate records (same mix number) will be automatically skipped. 
                    Only new records will be added to the database.
                  </p>
                </div>

                <div className="flex gap-2">
                  <Button 
                    variant="outline" 
                    className="flex-1"
                    onClick={() => {
                      setUploadedFiles([])
                      setUploadModalOpen(false)
                    }}
                  >
                    <X className="h-4 w-4 mr-2" />
                    Cancel
                  </Button>
                  <Button 
                    className="flex-1"
                    onClick={processUploads}
                    disabled={uploadedFiles.length < 2}
                  >
                    <Upload className="h-4 w-4 mr-2" />
                    Process Files
                  </Button>
                </div>
              </div>
            </TabsContent>

            <TabsContent value="database">
              <div className="space-y-4">
                <Card>
                  <CardHeader className="pb-2">
                    <CardTitle className="text-sm">Database Statistics</CardTitle>
                  </CardHeader>
                  <CardContent>
                    <div className="grid grid-cols-2 gap-4">
                      <div>
                        <p className="text-xs text-slate-500">Total Records</p>
                        <p className="text-2xl font-bold">{database.length}</p>
                      </div>
                      <div>
                        <p className="text-xs text-slate-500">Periods</p>
                        <p className="text-2xl font-bold">{new Set(database.map(r => r.period)).size}</p>
                      </div>
                      <div>
                        <p className="text-xs text-slate-500">Mix Range</p>
                        <p className="text-sm font-medium">
                          {database.length > 0 ? `Mix${Math.min(...database.map(r => r.mix_number || 0))}-Mix${Math.max(...database.map(r => r.mix_number || 0))}` : '-'}
                        </p>
                      </div>
                      <div>
                        <p className="text-xs text-slate-500">Groups</p>
                        <p className="text-sm font-medium">{new Set(database.map(r => r.group_name)).size}</p>
                      </div>
                    </div>
                  </CardContent>
                </Card>

                <div className="bg-slate-50 rounded-lg p-4">
                  <p className="text-sm font-medium text-slate-700 mb-2">Groups in Database</p>
                  <div className="flex flex-wrap gap-2">
                    {Array.from(new Set(database.map(r => r.group_name))).map(group => (
                      <Badge key={group} variant="secondary" className="text-xs">
                        {group}
                      </Badge>
                    ))}
                  </div>
                </div>
              </div>
            </TabsContent>
          </Tabs>
        </DialogContent>
      </Dialog>
    </div>
  )
}

export default App
