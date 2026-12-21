<script setup>
import { ref, computed, watch, onMounted } from 'vue'
import { 
  Printer, 
  Settings, 
  Trash2, 
  ArrowUp, 
  ArrowDown, 
  Plus, 
  Lock, 
  Unlock, 
  Download, 
  Upload, 
  Sun, 
  Moon, 
  Copy, 
  Calendar as CalendarIcon, 
  Sparkles,
  FileSpreadsheet,
  FileText,
  LogOut,
  GripVertical,
  ChevronRight,
  Info,
  Check,
  RotateCcw,
  Cloud,
  CloudOff,
  Loader2,
  SearchCheck,
  CheckCircle2,
  AlertTriangle,
  AlertCircle,
  ExternalLink
} from '@lucide/vue'
import defaultData from './defaultData.json'
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  AlignmentType,
  VerticalAlign,
  ShadingType
} from 'docx'
import { saveToCloud, subscribeToCloud } from './firebase'

// --- State Variables ---
const currentMode = ref('view') // 'view' = 檢視模式, 'edit' = 編輯模式
const isAuthorized = ref(false) // 編輯模式密碼驗證狀態
const showPasswordModal = ref(false)
const adminPasswordInput = ref('')
const passwordError = ref('')

const showSettingsPanel = ref(false)
const schoolName = ref('彰化縣伸港鄉新港國民小學')
const academicYear = ref('115')
const activeTab = ref('上學期') // '上學期' or '下學期'

// Table columns resizing
const colWidths = ref({
  week: 90,
  date: 160,
  events: 550,
  remark: 260
})

// Database initialized with defaultData
const db = ref(JSON.parse(JSON.stringify(defaultData)))

// Current visible rows and start date
const currentRows = ref([])
const currentStartDate = ref('')

// Modal state for bulk event import
const showEventModal = ref(false)
const targetRowIndex = ref(null)
const newEventText = ref('')

// Password settings state
const oldPasswordVal = ref('')
const newPasswordVal = ref('')
const confirmPasswordVal = ref('')
const passwordMsg = ref('')
const passwordMsgType = ref('success') // 'success' or 'error'

// Dark Mode State
const isDark = ref(false)

// Auto-save feedback message
const showSaveFeedback = ref(false)

// 雲端即時同步狀態 ('connected' | 'syncing' | 'offline' | 'connecting')
const cloudSyncStatus = ref('connecting')
const isRemoteUpdate = ref(false) // 避免雲端推送觸發本地重複保存循環
let cloudSaveTimer = null

// --- Helper: Default rows generator ---
const resetTabStructure = (semester) => {
  const isSem1 = semester === '上學期'
  const rows = []
  
  // Vacation start
  rows.push({ 
    id: 'vacation-start', 
    weekName: isSem1 ? '暑假' : '寒假', 
    dateRange: '', 
    events: [''], 
    remark: '' 
  })
  
  // Weeks 1 to 21
  for (let i = 1; i <= 21; i++) {
    rows.push({ 
      id: `week-${i}`, 
      weekName: `第${i}週`, 
      dateRange: '', 
      events: [''], 
      remark: '' 
    })
  }
  
  // Vacation end
  rows.push({ 
    id: 'vacation-end', 
    weekName: isSem1 ? '寒假' : '暑假', 
    dateRange: '', 
    events: [''], 
    remark: '' 
  })
  
  return rows
}

// 判斷該學年資料是否為全空白
const isYearDataEmpty = (yearObj) => {
  if (!yearObj || !yearObj.sem1 || !yearObj.sem1.rows) return true
  const sem1HasEvents = yearObj.sem1.rows.some(r => r.events && r.events.some(e => e && e.trim() !== ''))
  return !sem1HasEvents
}

// --- Data Synchronization ---
const loadDb = () => {
  const raw = localStorage.getItem('calendar_system_db')
  if (raw) {
    try {
      const parsed = JSON.parse(raw)
      db.value = {
        ...defaultData,
        ...parsed,
        colWidths: { ...(defaultData.colWidths || {}), ...(parsed.colWidths || {}) },
        years: { ...(defaultData.years || {}), ...(parsed.years || {}) }
      }
      // 如果 115 學年度為空白（先前本地快取到初始空模板），自動套入完整的預設行事曆資料
      if (isYearDataEmpty(db.value.years['115']) && defaultData.years['115']) {
        db.value.years['115'] = JSON.parse(JSON.stringify(defaultData.years['115']))
      }
    } catch (e) {
      console.error("Failed to parse calendar_system_db", e)
      db.value = JSON.parse(JSON.stringify(defaultData))
    }
  } else {
    // 首次開啟或無快取時，載入完整的預設行事曆資料
    db.value = JSON.parse(JSON.stringify(defaultData))
  }
  
  colWidths.value = db.value.colWidths || { week: 90, date: 160, events: 550, remark: 260 }
  schoolName.value = db.value.schoolName || '彰化縣伸港鄉新港國民小學'
  
  // Load current year and semester
  loadYearSemester()
}

// 還原/強制同步至預設 115 學年度行事曆資料
const resetToDefaultData = () => {
  if (confirm("確定要將資料還原為「115學年度預設重大行事曆」嗎？\n這將會覆蓋當前瀏覽器中的設定並同步為最新版本。")) {
    db.value = JSON.parse(JSON.stringify(defaultData))
    saveDb()
    loadDb()
    alert("✅ 已成功同步至 115 學年度預設重大行事曆！")
  }
}

const saveDb = (syncToCloud = true) => {
  if (isRemoteUpdate.value) return

  db.value.colWidths = colWidths.value
  db.value.schoolName = schoolName.value
  localStorage.setItem('calendar_system_db', JSON.stringify(db.value))
  
  // Show a brief auto-saved toast/feedback
  showSaveFeedback.value = true
  setTimeout(() => {
    showSaveFeedback.value = false
  }, 1500)

  // 雙向即時同步至 Firebase 雲端資料庫
  if (syncToCloud) {
    cloudSyncStatus.value = 'syncing'
    clearTimeout(cloudSaveTimer)
    cloudSaveTimer = setTimeout(async () => {
      const res = await saveToCloud(JSON.parse(JSON.stringify(db.value)))
      if (res.success) {
        cloudSyncStatus.value = 'connected'
      } else {
        cloudSyncStatus.value = 'offline'
      }
    }, 400)
  }
}

const loadYearSemester = () => {
  const yr = academicYear.value
  const sem = activeTab.value
  const semKey = sem === '上學期' ? 'sem1' : 'sem2'
  
  if (!db.value.years[yr]) {
    db.value.years[yr] = {}
  }
  
  if (!db.value.years[yr][semKey]) {
    db.value.years[yr][semKey] = {
      startDate: '',
      rows: resetTabStructure(sem)
    }
    saveDb()
  }
  
  currentRows.value = db.value.years[yr][semKey].rows
  currentStartDate.value = db.value.years[yr][semKey].startDate || ''
}

// Watchers for automatic saving
watch(currentRows, () => {
  saveDb()
}, { deep: true })

watch(currentStartDate, (newVal) => {
  const yr = academicYear.value
  const semKey = activeTab.value === '上學期' ? 'sem1' : 'sem2'
  if (db.value.years[yr] && db.value.years[yr][semKey]) {
    db.value.years[yr][semKey].startDate = newVal
    saveDb()
  }
})

watch(schoolName, () => {
  saveDb()
})

// Trigger reload on year or tab changes
const onYearChange = () => {
  loadYearSemester()
}

const switchTab = (tabName) => {
  if (activeTab.value !== tabName) {
    activeTab.value = tabName
    loadYearSemester()
  }
}

// --- Theme Switcher ---
const toggleTheme = () => {
  isDark.value = !isDark.value
  if (isDark.value) {
    document.documentElement.classList.add('dark')
    localStorage.setItem('calendar_theme', 'dark')
  } else {
    document.documentElement.classList.remove('dark')
    localStorage.setItem('calendar_theme', 'light')
  }
}

// --- Auth Protection ---
const toggleMode = (mode) => {
  if (mode === 'edit') {
    if (isAuthorized.value) {
      currentMode.value = 'edit'
    } else {
      adminPasswordInput.value = ''
      passwordError.value = ''
      showPasswordModal.value = true
    }
  } else {
    currentMode.value = 'view'
  }
}

const verifyPassword = () => {
  if (adminPasswordInput.value === db.value.savedPassword) {
    isAuthorized.value = true
    currentMode.value = 'edit'
    sessionStorage.setItem('isCalendarAuthorized', 'true')
    showPasswordModal.value = false
    passwordError.value = ''
  } else {
    passwordError.value = '密碼錯誤！請重試。'
  }
}

const logOutEdit = () => {
  isAuthorized.value = false
  currentMode.value = 'view'
  sessionStorage.removeItem('isCalendarAuthorized')
}

// Change password
const changePassword = () => {
  passwordMsg.value = ''
  if (oldPasswordVal.value !== db.value.savedPassword) {
    passwordMsg.value = '舊密碼輸入錯誤。'
    passwordMsgType.value = 'error'
    return
  }
  if (!newPasswordVal.value) {
    passwordMsg.value = '新密碼不得為空。'
    passwordMsgType.value = 'error'
    return
  }
  if (newPasswordVal.value !== confirmPasswordVal.value) {
    passwordMsg.value = '兩次輸入的新密碼不一致。'
    passwordMsgType.value = 'error'
    return
  }
  
  db.value.savedPassword = newPasswordVal.value
  saveDb()
  passwordMsg.value = '密碼變更成功！'
  passwordMsgType.value = 'success'
  oldPasswordVal.value = ''
  newPasswordVal.value = ''
  confirmPasswordVal.value = ''
}

// --- Event Editing Operations ---
const moveEventUp = (rowIndex, eventIndex) => {
  if (eventIndex > 0) {
    const events = currentRows.value[rowIndex].events
    const temp = events[eventIndex - 1]
    events[eventIndex - 1] = events[eventIndex]
    events[eventIndex] = temp
    saveDb()
  }
}

const moveEventDown = (rowIndex, eventIndex) => {
  const events = currentRows.value[rowIndex].events
  if (eventIndex < events.length - 1) {
    const temp = events[eventIndex + 1]
    events[eventIndex + 1] = events[eventIndex]
    events[eventIndex] = temp
    saveDb()
  }
}

const removeEvent = (rowIndex, eventIndex) => {
  currentRows.value[rowIndex].events.splice(eventIndex, 1)
  if (currentRows.value[rowIndex].events.length === 0) {
    currentRows.value[rowIndex].events.push('')
  }
  saveDb()
}

const addEmptyEventInline = (rowIndex) => {
  const events = currentRows.value[rowIndex].events
  if (events.length === 1 && events[0].trim() === '') {
    return
  }
  events.push('')
}

const openAddEventModal = (rowIndex) => {
  targetRowIndex.value = rowIndex
  newEventText.value = ''
  showEventModal.value = true
}

const confirmAddEvent = () => {
  if (newEventText.value.trim()) {
    const newEvents = newEventText.value.split('\n').filter(e => e.trim() !== '')
    const currentEvents = currentRows.value[targetRowIndex.value].events
    if (currentEvents.length === 1 && currentEvents[0].trim() === '') {
      currentRows.value[targetRowIndex.value].events = newEvents
    } else {
      currentRows.value[targetRowIndex.value].events.push(...newEvents)
    }
  }
  showEventModal.value = false
  saveDb()
}

// --- Date Math ---
const calculateDates = () => {
  if (!currentStartDate.value) return
  const d = new Date(currentStartDate.value)
  if (d.getDay() !== 0) {
    alert("請選擇「星期日」作為每週的開始時間！")
    return
  }
  const formatDate = (date) => {
    const mm = String(date.getMonth() + 1).padStart(2, '0')
    const dd = String(date.getDate()).padStart(2, '0')
    return `${mm}/${dd}`
  }
  for (let i = 1; i <= 21; i++) {
    let start = new Date(d.getTime() + (i - 1) * 7 * 24 * 60 * 60 * 1000)
    let end = new Date(start.getTime() + 6 * 24 * 60 * 60 * 1000)
    if (currentRows.value[i]) {
      currentRows.value[i].dateRange = `${formatDate(start)}~${formatDate(end)}`
    }
  }
  saveDb()
}

// --- Copy Prev Year ---
const copyPreviousYearData = () => {
  const prevYear = parseInt(academicYear.value) - 1
  if (isNaN(prevYear)) {
    alert("學年度格式錯誤，無法計算前一年度。")
    return
  }

  const prevYearStr = prevYear.toString()
  const prevYearDb = db.value.years[prevYearStr]
  const semKey = activeTab.value === '上學期' ? 'sem1' : 'sem2'
  
  if (!prevYearDb || !prevYearDb[semKey] || !prevYearDb[semKey].rows) {
    alert(`找不到 ${prevYearStr} 學年度 ${activeTab.value} 的舊資料。`)
    return
  }

  if (!confirm(`確定要載入 ${prevYearStr} 學年度「${activeTab.value}」的重大行事與備註嗎？\n⚠️ 警告：這將會覆蓋您目前學期表格中的行事與備註！`)) {
    return
  }

  const prevRows = prevYearDb[semKey].rows
  for (let i = 0; i < currentRows.value.length; i++) {
    if (prevRows[i]) {
      currentRows.value[i].events = [...prevRows[i].events]
      currentRows.value[i].remark = prevRows[i].remark
    }
  }
  saveDb()
  alert(`✅ 已成功載入 ${prevYearStr} 學年度資料！`)
}

// --- Column Resizing ---
let resizingCol = null
let startX = 0
let startWidth = 0

const startResize = (e, colName) => {
  resizingCol = colName
  startX = e.pageX
  startWidth = colWidths.value[colName] || 150
  
  document.addEventListener('mousemove', doResize)
  document.addEventListener('mouseup', stopResize)
  
  document.body.style.cursor = 'col-resize'
  document.body.style.userSelect = 'none'
}

const doResize = (e) => {
  if (!resizingCol) return
  const delta = e.pageX - startX
  colWidths.value[resizingCol] = Math.max(50, startWidth + delta)
}

const stopResize = () => {
  resizingCol = null
  document.removeEventListener('mousemove', doResize)
  document.removeEventListener('mouseup', stopResize)
  
  document.body.style.cursor = ''
  document.body.style.userSelect = ''
  saveDb()
}

// --- Drag & Drop Reordering ---
const dragSource = ref(null) // { rowIndex, eventIndex }
const dragOverRowIndex = ref(null)

const handleDragStart = (e, rowIndex, eventIndex) => {
  dragSource.value = { rowIndex, eventIndex }
  e.dataTransfer.effectAllowed = 'move'
}

const handleDragOver = (e, rowIndex) => {
  e.preventDefault()
  if (currentMode.value !== 'edit') return
  dragOverRowIndex.value = rowIndex
}

const handleDragLeave = () => {
  dragOverRowIndex.value = null
}

const handleDrop = (e, targetRowIndex) => {
  dragOverRowIndex.value = null
  if (currentMode.value !== 'edit' || !dragSource.value) return
  
  const { rowIndex: srcRowIndex, eventIndex: srcEventIndex } = dragSource.value
  if (srcRowIndex === targetRowIndex) {
    // Same row, dragging handles fine or ignores
    dragSource.value = null
    return
  }
  
  const eventText = currentRows.value[srcRowIndex].events[srcEventIndex]
  if (!eventText.trim()) {
    dragSource.value = null
    return
  }
  
  // Remove from source
  currentRows.value[srcRowIndex].events.splice(srcEventIndex, 1)
  if (currentRows.value[srcRowIndex].events.length === 0) {
    currentRows.value[srcRowIndex].events.push('')
  }
  
  // Add to target
  const targetEvents = currentRows.value[targetRowIndex].events
  if (targetEvents.length === 1 && targetEvents[0].trim() === '') {
    currentRows.value[targetRowIndex].events = [eventText]
  } else {
    currentRows.value[targetRowIndex].events.push(eventText)
  }
  
  dragSource.value = null
  saveDb()
}

// --- Export & Import ---
const exportJson = () => {
  const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(db.value, null, 2))
  const downloadAnchor = document.createElement('a')
  downloadAnchor.setAttribute("href", dataStr)
  downloadAnchor.setAttribute("download", `school_calendar_database_backup.json`)
  document.body.appendChild(downloadAnchor)
  downloadAnchor.click()
  downloadAnchor.remove()
}

const triggerImport = () => {
  const input = document.createElement('input')
  input.type = 'file'
  input.accept = '.json'
  input.onchange = (e) => {
    const file = e.target.files[0]
    if (!file) return
    const reader = new FileReader()
    reader.onload = (readerEvent) => {
      try {
        const parsed = JSON.parse(readerEvent.target.result)
        if (parsed.years && parsed.savedPassword) {
          db.value = {
            ...db.value,
            ...parsed,
            colWidths: parsed.colWidths || db.value.colWidths
          }
          saveDb()
          loadDb()
          alert("✅ 全系統行事曆資料庫匯入成功！")
        } else {
          alert("❌ 匯入失敗：此檔案非相容的重大行事曆備份格式。")
        }
      } catch (err) {
        alert("❌ 匯入失敗：檔案解析錯誤。")
      }
    }
    reader.readAsText(file)
  }
  input.click()
}

const exportCsv = () => {
  let csvContent = "\uFEFF" // UTF-8 BOM
  csvContent += "周次,起訖時間,重大行事,備註\n"
  
  currentRows.value.forEach(row => {
    const weekName = `"${row.weekName.replace(/"/g, '""')}"`
    const dateRange = `"${row.dateRange.replace(/"/g, '""')}"`
    const filteredEvents = row.events.filter(e => e.trim() !== '')
    const eventsStr = `"${filteredEvents.join('\n').replace(/"/g, '""')}"`
    const remark = `"${row.remark.replace(/"/g, '""')}"`
    
    csvContent += `${weekName},${dateRange},${eventsStr},${remark}\n`
  })
  
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' })
  const url = URL.createObjectURL(blob)
  const link = document.createElement("a")
  link.setAttribute("href", url)
  link.setAttribute("download", `${schoolName.value}_${academicYear.value}學年度_${activeTab.value}_重大行事曆.csv`)
  document.body.appendChild(link)
  link.click()
  document.body.removeChild(link)
}

const exportWord = async () => {
  const yr = academicYear.value
  const sem = activeTab.value
  const titleText = `${schoolName.value}${yr}學年度${sem}重大行事 課發會討論版`
  const fontSpec = { name: '微軟正黑體', eastAsia: '微軟正黑體' }
  const cellFontSize = 17 // 8.5pt (half-points)
  const colWidthsDxa = [1100, 1980, 5718, 2200] // Total 10998 dxa for A4 portrait with 0.8cm margins

  const borderStyle = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: '000000'
  }
  const tableBorders = {
    top: borderStyle,
    bottom: borderStyle,
    left: borderStyle,
    right: borderStyle,
    insideHorizontal: borderStyle,
    insideVertical: borderStyle
  }
  const cellMargins = { top: 35, bottom: 35, left: 75, right: 75 }

  const makeCellParagraphs = (lines, { align = AlignmentType.LEFT, bold = false } = {}) => {
    const cleanLines = lines.length > 0 ? lines : ['']
    return cleanLines.map(
      (line) =>
        new Paragraph({
          alignment: align,
          spacing: { before: 0, after: 0, line: 240 },
          children: [
            new TextRun({
              text: line,
              font: fontSpec,
              size: cellFontSize,
              bold
            })
          ]
        })
    )
  }

  const headerTitles = ['周次', '起訖時間', '重大行事', '備註']
  const headerRow = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: headerTitles.map((header, idx) =>
      new TableCell({
        width: { size: colWidthsDxa[idx], type: WidthType.DXA },
        verticalAlign: VerticalAlign.CENTER,
        margins: cellMargins,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'f2f2f2' },
        children: makeCellParagraphs([header], { align: AlignmentType.CENTER, bold: true })
      })
    )
  })

  const bodyRows = currentRows.value.map((row) => {
    const isVacation = row.id.includes('vacation')
    const shading = isVacation
      ? { type: ShadingType.CLEAR, color: 'auto', fill: 'fafafa' }
      : undefined
    const filteredEvents = row.events.filter((e) => e.trim() !== '')
    const remarkLines = row.remark ? row.remark.split('\\n') : []

    return new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: colWidthsDxa[0], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          margins: cellMargins,
          shading,
          children: makeCellParagraphs([row.weekName], { align: AlignmentType.CENTER, bold: true })
        }),
        new TableCell({
          width: { size: colWidthsDxa[1], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          margins: cellMargins,
          shading,
          children: makeCellParagraphs([row.dateRange || ''], { align: AlignmentType.CENTER })
        }),
        new TableCell({
          width: { size: colWidthsDxa[2], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          margins: cellMargins,
          shading,
          children: makeCellParagraphs(filteredEvents, { align: AlignmentType.LEFT })
        }),
        new TableCell({
          width: { size: colWidthsDxa[3], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          margins: cellMargins,
          shading,
          children: makeCellParagraphs(remarkLines, { align: AlignmentType.LEFT })
        })
      ]
    })
  })

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 }, // A4 portrait
            margin: { top: 340, bottom: 340, left: 454, right: 454 } // 0.6cm / 0.8cm
          }
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 80 },
            children: [
              new TextRun({
                text: titleText,
                font: fontSpec,
                size: 26, // 13pt
                bold: true
              })
            ]
          }),
          new Table({
            width: { size: 10998, type: WidthType.DXA },
            borders: tableBorders,
            rows: [headerRow, ...bodyRows]
          })
        ]
      }
    ]
  })

  const blob = await Packer.toBlob(doc)
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.setAttribute('href', url)
  link.setAttribute('download', `${titleText}.docx`)
  document.body.appendChild(link)
  link.click()
  document.body.removeChild(link)
  URL.revokeObjectURL(url)
}

const openSchoolCalendarDoc = async () => {
  const semKey = activeTab.value === '上學期' ? 'sem1' : 'sem2'
  try {
    const res = await fetch(`/api/open-school-calendar?sem=${semKey}`, { method: 'POST' })
    const data = await res.json().catch(() => ({}))
    if (!res.ok || !data.ok) {
      alert(`❌ 無法開啟檔案：${data.error || '請確認 H 槽雲端硬碟是否已掛載且檔案存在'}`)
    }
  } catch (err) {
    alert('❌ 無法連線至本地端開啟服務，請確認本地伺服器是否正常運行中。')
  }
}

// --- Auto-Checker Feature (一鍵自動檢查週數、日期、星期及內容) ---
const showCheckModal = ref(false)
const isChecking = ref(false)
const checkFilter = ref('all') // 'all', 'issues', 'passed'

const checkReport = ref({
  totalChecked: 0,
  errors: [],
  warnings: [],
  passed: []
})

const daysOfWeekNames = ['日', '一', '二', '三', '四', '五', '六']

const runAutoCheck = () => {
  isChecking.value = true
  showCheckModal.value = true
  checkFilter.value = 'all'

  const ay = parseInt(academicYear.value, 10) || 115
  const isSem1 = activeTab.value === '上學期'

  const errors = []
  const warnings = []
  const passed = []
  let totalItems = 0

  // 1. 檢查週次起訖時間連續性與標準格式
  currentRows.value.forEach((row) => {
    const isVacation = row.id.includes('vacation')

    if (row.dateRange && row.dateRange.trim()) {
      totalItems++
      const parts = row.dateRange.split('~')
      if (parts.length !== 2) {
        errors.push({
          week: row.weekName,
          type: '起訖格式錯誤',
          text: row.dateRange,
          reason: '起訖時間應使用「~」分隔，例如：02/07~02/13',
          suggestion: '請確認格式為 MM/DD~MM/DD'
        })
      } else {
        const [sm, sd] = parts[0].trim().split('/').map(Number)
        const [em, ed] = parts[1].trim().split('/').map(Number)

        if (!sm || !sd || !em || !ed) {
          errors.push({
            week: row.weekName,
            type: '日期數值異常',
            text: row.dateRange,
            reason: '起訖日期中的月份或日數無法正確解析',
            suggestion: '請確認月份介於 1~12，日期介於 1~31'
          })
        } else if (!isVacation) {
          const sYear = isSem1 ? (sm >= 7 ? ay + 1911 : ay + 1912) : (ay + 1912)
          const eYear = isSem1 ? (em >= 7 ? ay + 1911 : ay + 1912) : (ay + 1912)
          const sDate = new Date(sYear, sm - 1, sd)
          const eDate = new Date(eYear, em - 1, ed)

          const sDay = sDate.getDay() // 0 是週日
          const eDay = eDate.getDay() // 6 是週六
          const diffDays = Math.round((eDate - sDate) / (1000 * 60 * 60 * 24))

          if (sDay !== 0) {
            warnings.push({
              week: row.weekName,
              type: '起始日非星期日',
              text: `${parts[0]} (星期${daysOfWeekNames[sDay]})`,
              reason: `每週第一天標準為「星期日」，此處為「星期${daysOfWeekNames[sDay]}」`,
              suggestion: '若為標準學期週次，請確認起始日期是否從星期日算起'
            })
          }
          if (eDay !== 6) {
            warnings.push({
              week: row.weekName,
              type: '結束日非星期六',
              text: `${parts[1]} (星期${daysOfWeekNames[eDay]})`,
              reason: `每週最後一天標準為「星期六」，此處為「星期${daysOfWeekNames[eDay]}」`,
              suggestion: '若為標準學期週次，請確認結束日期是否算至星期六'
            })
          }
          if (diffDays !== 6) {
            warnings.push({
              week: row.weekName,
              type: '週次天數非7天',
              text: row.dateRange,
              reason: `此週起訖共 ${diffDays + 1} 天（標準為完整 7 天）`,
              suggestion: '請確認該週起訖日計算是否正確'
            })
          }

          if (sDay === 0 && eDay === 6 && diffDays === 6) {
            passed.push({
              week: row.weekName,
              text: row.dateRange,
              desc: `週次起訖標準完整 (週日~週六，共 7 天)`
            })
          }
        }
      }
    }

    // 2. 檢核重大行事與備註內容
    const textPool = [
      ...row.events.map(e => ({ text: e, source: '重大行事' })),
      ...(row.remark ? [{ text: row.remark, source: '備註' }] : [])
    ]

    textPool.forEach(({ text }) => {
      if (!text || !text.trim()) return

      // 錯別字防呆
      if (text.includes('補教教學')) {
        warnings.push({
          week: row.weekName,
          type: '疑似錯別字',
          text: text,
          reason: '偵測到「補教教學」，學校公文標準用語通常為「補救教學」',
          suggestion: '建議將「補教教學」修正為「補救教學」'
        })
      }

      // 未標示星期的日期區間檢查 (例如 06/24-06/25)
      const noWeekdayRegex = /(\d{1,2}\/\d{1,2})\s*[-~至到]\s*(\d{1,2}\/\d{1,2})/g
      let nwMatch
      while ((nwMatch = noWeekdayRegex.exec(text)) !== null) {
        const afterIndex = nwMatch.index + nwMatch[0].length
        const afterStr = text.substring(afterIndex, afterIndex + 10)
        if (!/[（(][日一二三四五六]/.test(afterStr)) {
          warnings.push({
            week: row.weekName,
            type: '格式建議',
            text: nwMatch[0],
            reason: `日期範圍「${nwMatch[0]}」未標示星期`,
            suggestion: '建議在日期後加上括號星期（如 06/24(四)~06/25(五)）以方便同仁檢視'
          })
        }
      }

      // 檢查明確指定星期的項目 (支援 05/27(四)、5月27日(四)、逢週六等，並防呆避免「1.05/31」被誤判為 1 月 5 日)
      const regex1 = /(?:(?<=\D)|^)(\d{1,2})[月\/](\d{1,2})(?:日)?(?:[^\d(（\n]{0,8})[（(](?:星期|週)?([日一二三四五六])[）)]/g
      const regex2 = /(?:(?<=\D)|^)(\d{1,2})[月\/](\d{1,2})(?:日)?(?:[^\d\n(（]{0,12})(?:逢|適逢|星期|週)([日一二三四五六])/g

      const seenInText = new Set()
      const matches = []

      let m
      while ((m = regex1.exec(text)) !== null) {
        const k = `${m[1]}/${m[2]}-${m[3]}`
        if (!seenInText.has(k)) {
          seenInText.add(k)
          matches.push({ raw: m[0], month: parseInt(m[1], 10), day: parseInt(m[2], 10), weekday: m[3] })
        }
      }
      while ((m = regex2.exec(text)) !== null) {
        const k = `${m[1]}/${m[2]}-${m[3]}`
        if (!seenInText.has(k)) {
          seenInText.add(k)
          matches.push({ raw: m[0], month: parseInt(m[1], 10), day: parseInt(m[2], 10), weekday: m[3] })
        }
      }

      matches.forEach(item => {
        totalItems++
        const eventYear = isSem1 ? (item.month >= 7 ? ay + 1911 : ay + 1912) : (ay + 1912)
        const dObj = new Date(eventYear, item.month - 1, item.day)
        const realWeekday = daysOfWeekNames[dObj.getDay()]

        if (realWeekday !== item.weekday) {
          errors.push({
            week: row.weekName,
            type: '日期星期不符',
            text: item.raw,
            reason: `文字標示為「星期${item.weekday}」，但 ${eventYear} 年 ${item.month} 月 ${item.day} 日實際為「星期${realWeekday}」`,
            suggestion: `請將星期修正為「星期${realWeekday}」`
          })
        } else {
          passed.push({
            week: row.weekName,
            text: item.raw,
            desc: `日期與星期正確吻合 (${eventYear}/${item.month}/${item.day} 為 星期${realWeekday})`
          })
        }

        // 跨週範圍檢核
        if (row.dateRange && row.dateRange.includes('~')) {
          const [sPart, ePart] = row.dateRange.split('~')
          const [sm, sd] = sPart.trim().split('/').map(Number)
          const [em, ed] = ePart.trim().split('/').map(Number)
          if (sm && sd && em && ed) {
            const sy = isSem1 ? (sm >= 7 ? ay + 1911 : ay + 1912) : (ay + 1912)
            const ey = isSem1 ? (em >= 7 ? ay + 1911 : ay + 1912) : (ay + 1912)
            const sTime = new Date(sy, sm - 1, sd, 0, 0, 0).getTime()
            const eTime = new Date(ey, em - 1, ed, 23, 59, 59).getTime()
            const tTime = dObj.getTime()

            if (tTime < sTime || tTime > eTime) {
              const diffToStart = Math.round((sTime - tTime) / (1000 * 60 * 60 * 24))
              if (diffToStart <= 2 && diffToStart > 0) {
                warnings.push({
                  week: row.weekName,
                  type: '跨週連假提示',
                  text: item.raw,
                  reason: `日期落在上一週之週末 (相距 ${diffToStart} 天)，屬於跨週連假合併標註`,
                  suggestion: '正常連假合併標記，無需特別調整'
                })
              } else if (isVacation) {
                passed.push({
                  week: row.weekName,
                  text: item.raw,
                  desc: `跨學期期初/備課日備註 (${item.month}/${item.day})`
                })
              } else {
                warnings.push({
                  week: row.weekName,
                  type: '事件日期跨週',
                  text: item.raw,
                  reason: `日期 (${item.month}/${item.day}) 不在該週起訖範圍 (${row.dateRange}) 內`,
                  suggestion: '請確認事件是否填寫在正確的週次'
                })
              }
            }
          }
        }
      })
    })
  })

  checkReport.value = {
    totalChecked: totalItems,
    errors,
    warnings,
    passed
  }
  isChecking.value = false
}

const triggerPrint = () => {
  window.print()
}

// --- Lifecycle Hooks ---
onMounted(() => {
  // Theme check
  const savedTheme = localStorage.getItem('calendar_theme')
  if (savedTheme === 'dark' || (!savedTheme && window.matchMedia('(prefers-color-scheme: dark)').matches)) {
    isDark.value = true
    document.documentElement.classList.add('dark')
  } else {
    isDark.value = false
    document.documentElement.classList.remove('dark')
  }
  
  // Session Auth check
  if (sessionStorage.getItem('isCalendarAuthorized') === 'true') {
    isAuthorized.value = true
  }
  
  // Load Database from local cache first for instant rendering
  loadDb()

  // 啟動 Firebase 雲端即時雙向同步
  subscribeToCloud((cloudData) => {
    if (cloudData && cloudData.years) {
      isRemoteUpdate.value = true
      db.value = {
        ...defaultData,
        ...cloudData,
        colWidths: { ...(defaultData.colWidths || {}), ...(cloudData.colWidths || {}) },
        years: { ...(defaultData.years || {}), ...(cloudData.years || {}) }
      }
      colWidths.value = db.value.colWidths || { week: 90, date: 160, events: 550, remark: 260 }
      schoolName.value = db.value.schoolName || '彰化縣伸港鄉新港國民小學'
      localStorage.setItem('calendar_system_db', JSON.stringify(db.value))
      loadYearSemester()
      cloudSyncStatus.value = 'connected'
      setTimeout(() => {
        isRemoteUpdate.value = false
      }, 200)
    } else {
      // 雲端首次尚無文檔時，自動將 115 預設資料寫入雲端
      cloudSyncStatus.value = 'syncing'
      saveToCloud(JSON.parse(JSON.stringify(db.value))).then(() => {
        cloudSyncStatus.value = 'connected'
      }).catch(() => {
        cloudSyncStatus.value = 'offline'
      })
    }
  })
})
</script>

<template>
  <div class="app-container">
    <div class="glass-card">
      
      <!-- Dashboard Top Header Bar (Hidden in Printing) -->
      <header class="dashboard-header no-print">
        <div class="brand-section">
          <Sparkles class="w-8 h-8 text-yellow-300 animate-pulse" />
          <input 
            type="text" 
            v-model="academicYear" 
            @change="onYearChange" 
            class="academic-year-input"
            placeholder="115"
          >
          <span class="system-title">學年度重大行事曆系統</span>
          
          <!-- Cloud Realtime sync status indicator -->
          <div class="flex items-center text-xs bg-white/20 px-2.5 py-1 rounded-full text-white/95 gap-1.5 ml-2 font-medium transition-all" style="backdrop-filter: blur(4px);">
            <template v-if="cloudSyncStatus === 'connected'">
              <span class="w-2 h-2 rounded-full bg-emerald-400 animate-pulse"></span>
              <Cloud class="w-3.5 h-3.5 text-emerald-300" />
              <span>雲端即時同步</span>
            </template>
            <template v-else-if="cloudSyncStatus === 'syncing'">
              <span class="w-2 h-2 rounded-full bg-amber-400"></span>
              <Loader2 class="w-3.5 h-3.5 text-amber-300 animate-spin" />
              <span>同步中...</span>
            </template>
            <template v-else>
              <span class="w-2 h-2 rounded-full bg-slate-400"></span>
              <CloudOff class="w-3.5 h-3.5 text-slate-300" />
              <span>本機離線模式</span>
            </template>
          </div>
        </div>
        
        <div class="control-section">
          <!-- Dark / Light mode toggle -->
          <button @click="toggleTheme" class="theme-toggle-btn" title="切換深/淺色模式">
            <Sun v-if="isDark" class="w-5 h-5 text-yellow-300" />
            <Moon v-else class="w-5 h-5 text-indigo-100" />
          </button>
          
          <!-- Edit/View Switcher -->
          <div class="btn-group">
            <button 
              @click="toggleMode('view')" 
              :class="{'active': currentMode === 'view'}"
              class="btn-toggle"
            >
              <Unlock class="w-4 h-4" /> 檢視模式
            </button>
            <button 
              @click="toggleMode('edit')" 
              :class="{'active': currentMode === 'edit'}"
              class="btn-toggle"
            >
              <Lock class="w-4 h-4" /> 編輯模式
            </button>
          </div>

          <!-- Lock/Logout button in edit mode -->
          <button 
            v-if="currentMode === 'edit'" 
            @click="logOutEdit"
            class="btn btn-secondary py-2 border-slate-400 text-sm hover:bg-slate-100 dark:hover:bg-slate-800"
            title="鎖定並退出編輯"
          >
            <LogOut class="w-4 h-4" /> 鎖定
          </button>

          <!-- Settings panel toggle -->
          <button 
            @click="showSettingsPanel = !showSettingsPanel"
            :class="{'bg-white/25 text-white': showSettingsPanel, 'text-white/80': !showSettingsPanel}"
            class="theme-toggle-btn" 
            title="系統與資料庫設定"
          >
            <Settings class="w-5 h-5" />
          </button>

          <!-- One-Click Auto Check Button -->
          <button @click="runAutoCheck" class="btn btn-check" title="一鍵自動檢查週數、日期、星期及內容防呆">
            <SearchCheck class="w-4 h-4" /> 一鍵檢查
          </button>

          <!-- Export Word -->
          <button @click="exportWord" class="btn btn-primary" style="background-color: hsl(210, 80%, 42%);" title="匯出 Word 討論版">
            <FileText class="w-4 h-4" /> 匯出 Word
          </button>

          <!-- Open Cloud Drive Full Calendar Docx -->
          <button
            @click="openSchoolCalendarDoc"
            class="btn btn-primary"
            style="background-color: hsl(25, 85%, 48%);"
            :title="activeTab === '上學期' ? '開啟上學期雲端行事曆 (.docx)' : '開啟下學期雲端行事曆 (.docx)'"
          >
            <ExternalLink class="w-4 h-4" /> 開啟雲端行事曆
          </button>

          <!-- Print Trigger -->
          <button @click="triggerPrint" class="btn btn-success">
            <Printer class="w-4 h-4" /> 列印 / 儲存 PDF
          </button>
        </div>
      </header>

      <!-- Advanced Settings Panel (Hidden in Printing) -->
      <section v-if="showSettingsPanel" class="settings-panel no-print">
        <div class="settings-group border-r border-color pr-4">
          <h3 class="setting-card-title"><Sparkles class="w-4 h-4 text-purple-500" /> 系統客製化設定</h3>
          <div class="form-group mt-2">
            <label class="form-label">學校名稱</label>
            <input type="text" v-model="schoolName" class="form-input" placeholder="例如：新港國民小學">
          </div>
          <div class="form-group">
            <label class="form-label">目前學年度</label>
            <input type="text" v-model="academicYear" @change="onYearChange" class="form-input">
          </div>
        </div>

        <div class="settings-group border-r border-color pr-4">
          <h3 class="setting-card-title"><Lock class="w-4 h-4 text-indigo-500" /> 變更編輯管理密碼</h3>
          <div class="form-group mt-2">
            <input type="password" v-model="oldPasswordVal" class="form-input mb-2" placeholder="請輸入舊密碼">
            <input type="password" v-model="newPasswordVal" class="form-input mb-2" placeholder="輸入新密碼">
            <input type="password" v-model="confirmPasswordVal" class="form-input" placeholder="確認新密碼">
          </div>
          <button @click="changePassword" class="btn btn-primary w-full text-xs py-2">確認修改密碼</button>
          <p v-if="passwordMsg" :class="passwordMsgType === 'success' ? 'text-green-500' : 'text-red-500'" class="text-xs mt-2 font-medium">
            {{ passwordMsg }}
          </p>
        </div>

        <div class="settings-group">
          <h3 class="setting-card-title"><Download class="w-4 h-4 text-emerald-500" /> 資料庫匯入與備份</h3>
          <p class="text-xs text-muted mb-4">本系統完全使用本機 LocalStorage 儲存，建議定期匯出備份以防資料遺失。</p>
          <div class="flex flex-col gap-2">
            <button @click="exportJson" class="btn btn-secondary w-full text-left py-2 text-xs">
              <Download class="w-4 h-4 text-indigo-500" /> 匯出系統完整備份 (JSON)
            </button>
            <button @click="triggerImport" class="btn btn-secondary w-full text-left py-2 text-xs">
              <Upload class="w-4 h-4 text-indigo-500" /> 匯入系統備份檔 (JSON)
            </button>
            <button @click="exportCsv" class="btn btn-secondary w-full text-left py-2 text-xs">
              <FileSpreadsheet class="w-4 h-4 text-green-600" /> 匯出當前學期行事曆為 Excel (CSV)
            </button>
            <button @click="exportWord" class="btn btn-secondary w-full text-left py-2 text-xs">
              <FileText class="w-4 h-4 text-blue-600" /> 匯出當前學期行事曆為 Word (.docx)
            </button>
            <button @click="resetToDefaultData" class="btn btn-secondary w-full text-left py-2 text-xs border-amber-300 hover:bg-amber-50 dark:hover:bg-amber-950 text-amber-700 dark:text-amber-400">
              <RotateCcw class="w-4 h-4 text-amber-600" /> 🔄 還原/同步至預設 115 行事曆
            </button>
          </div>
        </div>
      </section>

      <!-- Semester Tab Switches (Hidden in Printing) -->
      <nav class="tabs-navigation no-print">
        <button 
          @click="switchTab('上學期')" 
          :class="{'active': activeTab === '上學期'}"
          class="tab-btn"
        >
          上學期
        </button>
        <button 
          @click="switchTab('下學期')" 
          :class="{'active': activeTab === '下學期'}"
          class="tab-btn"
        >
          下學期
        </button>
      </nav>

      <!-- Edit Mode Toolbar (Hidden in Printing, Visible only in Edit Mode) -->
      <div v-if="currentMode === 'edit'" class="tool-settings-bar no-print">
        <!-- Date calculator input -->
        <div class="setting-card">
          <h4 class="setting-card-title">
            <CalendarIcon class="w-4 h-4 text-indigo-500" /> 
            設定第1週開始時間 (星期日)
          </h4>
          <div class="setting-card-content">
            <input 
              type="date" 
              v-model="currentStartDate" 
              @change="calculateDates" 
              class="input-date"
            >
            <div class="help-text">
              選擇週日後，系統會自動遞增推算第 1 ~ 21 週的日期區間。
            </div>
          </div>
        </div>

        <!-- Copy prev year data -->
        <div class="setting-card max-w-xs flex justify-center items-center">
          <button @click="copyPreviousYearData" class="btn btn-secondary w-full border-dashed py-3">
            <Copy class="w-4 h-4 text-orange-500" /> 
            沿用 {{ parseInt(academicYear) - 1 || '前一' }} 學年重大行事與備註
          </button>
        </div>
      </div>

      <!-- Main Calendar Title (Always Visible, dynamic styles for printing) -->
      <div class="view-title-section">
        <h1 class="view-school-title">
          {{ schoolName }}{{ academicYear }}學年度{{ activeTab }}重大行事
        </h1>
        <div class="view-sub-title">課發會討論版本</div>
      </div>

      <!-- Table Area -->
      <div class="table-wrapper">
        <table class="calendar-table">
          <thead>
            <tr>
              <!-- Week Column -->
              <th :style="{ width: colWidths.week + 'px' }">
                周次
                <div class="resize-handle no-print" @mousedown.prevent="startResize($event, 'week')"></div>
              </th>
              
              <!-- Date Range Column -->
              <th :style="{ width: colWidths.date + 'px' }">
                起訖時間
                <div class="resize-handle no-print" @mousedown.prevent="startResize($event, 'date')"></div>
              </th>
              
              <!-- Events Column -->
              <th :style="{ width: colWidths.events + 'px' }">
                重大行事
                <div class="resize-handle no-print" @mousedown.prevent="startResize($event, 'events')"></div>
              </th>
              
              <!-- Remarks Column -->
              <th :style="{ width: colWidths.remark + 'px' }">
                備註
                <div class="resize-handle no-print" @mousedown.prevent="startResize($event, 'remark')"></div>
              </th>
            </tr>
          </thead>
          <tbody>
            <tr 
              v-for="(row, rowIndex) in currentRows" 
              :key="row.id"
              :class="{
                'row-vacation': row.id.includes('vacation'),
                'drag-over-row': dragOverRowIndex === rowIndex
              }"
              @dragover="handleDragOver($event, rowIndex)"
              @dragleave="handleDragLeave"
              @drop="handleDrop($event, rowIndex)"
            >
              <!-- Week Cell -->
              <td class="week-cell">
                {{ row.weekName }}
              </td>
              
              <!-- Date Range Cell -->
              <td class="date-cell">
                <input 
                  v-if="currentMode === 'edit'" 
                  type="text" 
                  v-model="row.dateRange"
                  class="date-input-inline"
                  placeholder="例如: 08/30~09/05"
                >
                <span v-else>{{ row.dateRange || '—' }}</span>
              </td>
              
              <!-- Events Cell -->
              <td>
                <!-- View Mode List -->
                <ul v-if="currentMode === 'view'" class="event-list">
                  <template v-for="(event, eIdx) in row.events" :key="eIdx">
                    <li v-if="event.trim() !== ''" class="event-item-view">
                      {{ event }}
                    </li>
                  </template>
                  <li v-if="row.events.filter(e => e.trim() !== '').length === 0" class="text-muted text-sm italic">
                    無安排行事
                  </li>
                </ul>

                <!-- Edit Mode Drag-and-Drop Event Editor -->
                <div v-else class="event-editor-container">
                  <div 
                    v-for="(event, eIdx) in row.events" 
                    :key="eIdx" 
                    class="event-item-edit"
                    draggable="true"
                    @dragstart="handleDragStart($event, rowIndex, eIdx)"
                  >
                    <!-- Drag handle icon -->
                    <div class="event-drag-handle" title="拖曳搬移事件到別週">
                      <GripVertical class="w-4 h-4" />
                    </div>
                    
                    <input 
                      type="text" 
                      v-model="row.events[eIdx]" 
                      class="event-input-inline" 
                      placeholder="請輸入行事內容..."
                    >

                    <!-- Control buttons -->
                    <button 
                      @click="moveEventUp(rowIndex, eIdx)" 
                      :disabled="eIdx === 0"
                      class="btn-icon-only" 
                      title="往上移"
                    >
                      <ArrowUp class="w-3.5 h-3.5" />
                    </button>
                    <button 
                      @click="moveEventDown(rowIndex, eIdx)" 
                      :disabled="eIdx === row.events.length - 1"
                      class="btn-icon-only" 
                      title="往下移"
                    >
                      <ArrowDown class="w-3.5 h-3.5" />
                    </button>
                    <button 
                      @click="removeEvent(rowIndex, eIdx)" 
                      class="btn-icon-only text-red-500 hover:text-red-600 hover:bg-red-50" 
                      title="刪除"
                    >
                      <Trash2 class="w-3.5 h-3.5" />
                    </button>
                  </div>

                  <!-- Quick Add buttons -->
                  <div class="flex gap-2">
                    <button @click="addEmptyEventInline(rowIndex)" class="btn-add-event-popup">
                      <Plus class="w-3 h-3" /> 新增單行
                    </button>
                    <button @click="openAddEventModal(rowIndex)" class="btn-add-event-popup">
                      <Sparkles class="w-3 h-3" /> 批次新增事件
                    </button>
                  </div>
                </div>
              </td>
              
              <!-- Remark Cell -->
              <td>
                <textarea 
                  v-if="currentMode === 'edit'" 
                  v-model="row.remark" 
                  class="remark-textarea"
                  placeholder="輸入備註事項..."
                ></textarea>
                <div v-else class="remark-text">{{ row.remark || '—' }}</div>
              </td>
            </tr>
          </tbody>
        </table>
      </div>

    </div>

    <!-- Modals (Hidden in Printing) -->
    
    <!-- Admin Unlock Password Modal -->
    <div v-if="showPasswordModal" class="modal-overlay no-print">
      <div class="modal-content">
        <header class="modal-header">
          <h3 class="modal-title flex items-center gap-2">
            <Lock class="w-5 h-5 text-indigo-500" />
            解鎖編輯模式
          </h3>
          <button @click="showPasswordModal = false" class="text-slate-400 hover:text-slate-600 font-bold">✕</button>
        </header>
        <div class="modal-body">
          <p class="text-sm text-slate-500 mb-4">
            此頁面已發布在網路，為了防止未授權更改，進入編輯模式需要輸入管理密碼。
            <br>
            <span class="text-xs font-semibold text-indigo-600">(本機預設密碼為: admin123)</span>
          </p>
          <div class="form-group">
            <label class="form-label">請輸入管理密碼</label>
            <input 
              type="password" 
              v-model="adminPasswordInput" 
              @keyup.enter="verifyPassword"
              class="form-input" 
              placeholder="••••••••" 
              autofocus
            >
            <span v-if="passwordError" class="text-red-500 text-xs mt-1 block font-medium">
              {{ passwordError }}
            </span>
          </div>
        </div>
        <footer class="modal-footer">
          <button @click="showPasswordModal = false" class="btn btn-secondary py-2">取消</button>
          <button @click="verifyPassword" class="btn btn-primary py-2">解鎖並進入編輯</button>
        </footer>
      </div>
    </div>

    <!-- Auto-Checker Result Modal -->
    <div v-if="showCheckModal" class="modal-overlay no-print" @click.self="showCheckModal = false">
      <div class="modal-content modal-content-lg">
        <header class="modal-header">
          <h3 class="modal-title flex items-center gap-2">
            <SearchCheck class="w-5 h-5 text-purple-600" />
            行事曆智慧檢核報告 ({{ academicYear }}學年度 {{ activeTab }})
          </h3>
          <button @click="showCheckModal = false" class="text-slate-400 hover:text-slate-600 font-bold">✕</button>
        </header>

        <div class="modal-body modal-body-scroll">
          <!-- Summary Cards -->
          <div class="flex flex-wrap gap-3 mb-4">
            <div class="check-stat-card border-red-200 dark:border-red-900 bg-red-50/50 dark:bg-red-950/20">
              <span class="text-xs font-semibold text-red-600 dark:text-red-400 flex items-center gap-1">
                <AlertCircle class="w-3.5 h-3.5" /> 嚴重錯誤
              </span>
              <span class="text-xl font-bold text-red-700 dark:text-red-300">{{ checkReport.errors.length }} 項</span>
            </div>

            <div class="check-stat-card border-amber-200 dark:border-amber-900 bg-amber-50/50 dark:bg-amber-950/20">
              <span class="text-xs font-semibold text-amber-600 dark:text-amber-400 flex items-center gap-1">
                <AlertTriangle class="w-3.5 h-3.5" /> 建議提醒
              </span>
              <span class="text-xl font-bold text-amber-700 dark:text-amber-300">{{ checkReport.warnings.length }} 項</span>
            </div>

            <div class="check-stat-card border-emerald-200 dark:border-emerald-900 bg-emerald-50/50 dark:bg-emerald-950/20">
              <span class="text-xs font-semibold text-emerald-600 dark:text-emerald-400 flex items-center gap-1">
                <CheckCircle2 class="w-3.5 h-3.5" /> 檢驗通過
              </span>
              <span class="text-xl font-bold text-emerald-700 dark:text-emerald-300">{{ checkReport.passed.length }} 項</span>
            </div>
          </div>

          <!-- All Clear Banner -->
          <div v-if="checkReport.errors.length === 0 && checkReport.warnings.length === 0" class="p-4 rounded-lg bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 flex items-start gap-3 my-2">
            <CheckCircle2 class="w-6 h-6 text-emerald-600 dark:text-emerald-400 flex-shrink-0 mt-0.5" />
            <div>
              <h4 class="font-bold text-emerald-800 dark:text-emerald-200">太棒了！所有檢驗項目全部通過</h4>
              <p class="text-xs text-emerald-700 dark:text-emerald-300 mt-1">
                本學期所有 21 週的連續日期範圍、各項行事之「日期與星期對照」完全精確吻合，無任何衝突或錯別字！
              </p>
            </div>
          </div>

          <!-- Filter Pills -->
          <div class="flex items-center gap-2 mb-3 pb-2 border-b border-color">
            <span class="text-xs font-semibold text-secondary">篩選顯示：</span>
            <button 
              @click="checkFilter = 'all'" 
              :class="{'bg-purple-600 text-white shadow-sm': checkFilter === 'all', 'bg-slate-100 dark:bg-slate-800 text-secondary': checkFilter !== 'all'}"
              class="px-2.5 py-1 rounded-full text-xs font-medium transition cursor-pointer"
            >
              全部 ({{ checkReport.errors.length + checkReport.warnings.length + checkReport.passed.length }})
            </button>
            <button 
              @click="checkFilter = 'issues'" 
              :class="{'bg-red-600 text-white shadow-sm': checkFilter === 'issues', 'bg-slate-100 dark:bg-slate-800 text-secondary': checkFilter !== 'issues'}"
              class="px-2.5 py-1 rounded-full text-xs font-medium transition cursor-pointer"
            >
              需注意 ({{ checkReport.errors.length + checkReport.warnings.length }})
            </button>
            <button 
              @click="checkFilter = 'passed'" 
              :class="{'bg-emerald-600 text-white shadow-sm': checkFilter === 'passed', 'bg-slate-100 dark:bg-slate-800 text-secondary': checkFilter !== 'passed'}"
              class="px-2.5 py-1 rounded-full text-xs font-medium transition cursor-pointer"
            >
              通過項目 ({{ checkReport.passed.length }})
            </button>
          </div>

          <!-- Items List -->
          <div class="space-y-2">
            <!-- Errors -->
            <template v-if="checkFilter === 'all' || checkFilter === 'issues'">
              <div 
                v-for="(err, i) in checkReport.errors" 
                :key="'err-' + i" 
                class="check-item-card error"
              >
                <div class="flex items-center justify-between">
                  <span class="font-bold text-red-700 dark:text-red-300 flex items-center gap-1.5">
                    <AlertCircle class="w-4 h-4 text-red-600" />
                    【{{ err.week }}】{{ err.type }}
                  </span>
                  <span class="text-xs px-2 py-0.5 rounded bg-red-200/60 dark:bg-red-900/60 text-red-800 dark:text-red-200 font-semibold">嚴重錯誤</span>
                </div>
                <div class="text-xs text-primary font-mono bg-white/60 dark:bg-black/20 p-1.5 rounded">
                  內容：{{ err.text }}
                </div>
                <div class="text-xs text-red-700 dark:text-red-300 font-medium">
                  原因：{{ err.reason }}
                </div>
                <div class="text-xs text-secondary">
                  💡 建議修正：{{ err.suggestion }}
                </div>
              </div>
            </template>

            <!-- Warnings -->
            <template v-if="checkFilter === 'all' || checkFilter === 'issues'">
              <div 
                v-for="(warn, i) in checkReport.warnings" 
                :key="'warn-' + i" 
                class="check-item-card warning"
              >
                <div class="flex items-center justify-between">
                  <span class="font-bold text-amber-700 dark:text-amber-300 flex items-center gap-1.5">
                    <AlertTriangle class="w-4 h-4 text-amber-600" />
                    【{{ warn.week }}】{{ warn.type }}
                  </span>
                  <span class="text-xs px-2 py-0.5 rounded bg-amber-200/60 dark:bg-amber-900/60 text-amber-800 dark:text-amber-200 font-semibold">建議確認</span>
                </div>
                <div class="text-xs text-primary font-mono bg-white/60 dark:bg-black/20 p-1.5 rounded">
                  內容：{{ warn.text }}
                </div>
                <div class="text-xs text-amber-700 dark:text-amber-300 font-medium">
                  說明：{{ warn.reason }}
                </div>
                <div v-if="warn.suggestion" class="text-xs text-secondary">
                  💡 建議：{{ warn.suggestion }}
                </div>
              </div>
            </template>

            <!-- Passed Items -->
            <template v-if="checkFilter === 'all' || checkFilter === 'passed'">
              <div 
                v-for="(pass, i) in checkReport.passed" 
                :key="'pass-' + i" 
                class="check-item-card passed opacity-80 hover:opacity-100 transition"
              >
                <div class="flex items-center justify-between">
                  <span class="font-semibold text-emerald-800 dark:text-emerald-200 flex items-center gap-1.5">
                    <CheckCircle2 class="w-3.5 h-3.5 text-emerald-600" />
                    【{{ pass.week }}】{{ pass.text }}
                  </span>
                  <span class="text-[11px] text-emerald-700 dark:text-emerald-300">正確吻合</span>
                </div>
                <div class="text-xs text-secondary">
                  {{ pass.desc }}
                </div>
              </div>
            </template>

            <!-- Empty State for filter -->
            <div v-if="checkFilter === 'issues' && checkReport.errors.length === 0 && checkReport.warnings.length === 0" class="text-center py-8 text-secondary text-sm">
              ✨ 無任何待確認的問題！
            </div>
          </div>
        </div>

        <footer class="modal-footer">
          <button @click="runAutoCheck" class="btn btn-secondary py-2">🔄 重新檢核</button>
          <button @click="showCheckModal = false" class="btn btn-primary py-2">完成檢閱</button>
        </footer>
      </div>
    </div>

    <!-- Bulk Event Add Modal -->
    <div v-if="showEventModal" class="modal-overlay no-print">
      <div class="modal-content">
        <header class="modal-header">
          <h3 class="modal-title">批次新增重大行事</h3>
          <button @click="showEventModal = false" class="text-slate-400 hover:text-slate-600 font-bold">✕</button>
        </header>
        <div class="modal-body">
          <p class="text-xs text-muted mb-2">請在下方逐行輸入多個行事事件。按下 Enter 換行代表新增下一筆。</p>
          <textarea 
            v-model="newEventText" 
            class="form-textarea" 
            placeholder="例如：&#10;期中定期評量&#10;校慶體育發表會&#10;第二次領域會議"
            autofocus
          ></textarea>
        </div>
        <footer class="modal-footer">
          <button @click="showEventModal = false" class="btn btn-secondary py-2">取消</button>
          <button @click="confirmAddEvent" class="btn btn-primary py-2">確認批次新增</button>
        </footer>
      </div>
    </div>

    <!-- Saved Auto indicator Toast -->
    <transition name="fade">
      <div v-if="showSaveFeedback" class="fixed bottom-6 right-6 z-50 bg-slate-900/90 dark:bg-white/95 text-white dark:text-slate-900 px-4 py-2.5 rounded-lg shadow-lg flex items-center gap-2 border border-slate-700/50 text-sm font-medium">
        <Check class="w-4 h-4 text-green-400 dark:text-green-600" />
        <span>變更已自動存檔</span>
      </div>
    </transition>

  </div>
</template>

<style scoped>
.fade-enter-active,
.fade-leave-active {
  transition: opacity 0.2s ease;
}

.fade-enter-from,
.fade-leave-to {
  opacity: 0;
}
</style>
