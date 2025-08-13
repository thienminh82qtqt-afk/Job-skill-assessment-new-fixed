import React, { useMemo, useState } from 'react'
import { motion } from 'framer-motion'
import { Download, RefreshCcw, CheckCircle2, Globe } from 'lucide-react'
import * as XLSX from 'xlsx'
import { Card, CardContent, CardHeader, CardTitle } from './components/ui/card.jsx'
import { Button } from './components/ui/button.jsx'
import { Input } from './components/ui/input.jsx'
import { Select } from './components/ui/select.jsx'

const SECTIONS = [
  {
    id: 'group1',
    viTitle: '1. Kiến thức & kỹ năng tìm việc (20đ)',
    enTitle: '1. Job search knowledge & skills (20)',
    items: [
      { id: 'market', vi: 'Hiểu biết thị trường lao động', en: 'Labour market understanding' },
      { id: 'tools', vi: 'Kỹ năng sử dụng công cụ tìm việc', en: 'Using job search tools' },
      { id: 'cv', vi: 'Kỹ năng viết hồ sơ & CV', en: 'Resume/CV writing skills' },
      { id: 'interview', vi: 'Kỹ năng ứng tuyển & phỏng vấn', en: 'Application & interview skills' },
    ],
  },
  {
    id: 'group2',
    viTitle: '2. Năng lực nghề nghiệp & chuyên môn (25đ)',
    enTitle: '2. Occupational capability & expertise (25)',
    items: [
      { id: 'qual', vi: 'Trình độ chuyên môn/kỹ thuật', en: 'Professional/technical level' },
      { id: 'hands', vi: 'Kỹ năng thực hành nghề', en: 'Hands-on job skills' },
      { id: 'assistive', vi: 'Khả năng dùng công nghệ hỗ trợ', en: 'Assistive tech use capability' },
      { id: 'soft', vi: 'Kỹ năng mềm', en: 'Soft skills' },
      { id: 'learn', vi: 'Khả năng học hỏi & thích ứng', en: 'Learning & adaptability' },
    ],
  },
  {
    id: 'group3',
    viTitle: '3. Tự quản & thái độ (20đ)',
    enTitle: '3. Self-management & attitude (20)',
    items: [
      { id: 'confidence', vi: 'Tự tin & động lực tìm việc', en: 'Confidence & motivation' },
      { id: 'time', vi: 'Quản lý thời gian & kế hoạch', en: 'Time management & planning' },
      { id: 'discipline', vi: 'Kỷ luật & trách nhiệm', en: 'Discipline & responsibility' },
      { id: 'attitude', vi: 'Thái độ tích cực', en: 'Positive attitude' },
    ],
  },
  {
    id: 'group4',
    viTitle: '4. Sức khỏe & khả năng làm việc (15đ)',
    enTitle: '4. Health & work capacity (15)',
    items: [
      { id: 'health', vi: 'Sức khỏe phù hợp', en: 'Appropriate health status' },
      { id: 'mobility', vi: 'Khả năng di chuyển / tiếp cận', en: 'Mobility / accessibility' },
      { id: 'support_env', vi: 'Sẵn sàng về môi trường hỗ trợ', en: 'Workplace support readiness' },
    ],
  },
  {
    id: 'group5',
    viTitle: '5. Mạng lưới hỗ trợ (20đ)',
    enTitle: '5. Support network (20)',
    items: [
      { id: 'family', vi: 'Quan hệ cá nhân & gia đình hỗ trợ', en: 'Family/personal support' },
      { id: 'orgs', vi: 'Liên kết với tổ chức hỗ trợ NKT', en: 'Links to disability support orgs' },
      { id: 'incentives', vi: 'Khả năng tận dụng ưu đãi tuyển dụng', en: 'Use of hiring incentives' },
      { id: 'info', vi: 'Tiếp cận thông tin tuyển dụng', en: 'Access to job information' },
    ],
  },
]

const I18N = {
  vi: {
    appTitle: 'Đánh giá năng lực tìm việc (NKT)',
    infoTitle: '1) Thông tin người được đánh giá',
    name: 'Họ tên',
    phone: 'Số điện thoại',
    evaluator: 'Người đánh giá',
    date: 'Ngày đánh giá',
    scoringTitle: '2) Chấm điểm theo tiêu chí',
    resultTitle: '3) Kết quả',
    totalLabel: 'Tổng điểm',
    classifyLabel: 'Phân loại',
    exportBtn: 'Tải Excel',
    resetBtn: 'Làm mới điểm',
    placeholderName: 'Nguyễn Văn A',
    placeholderPhone: '090...',
    placeholderEvaluator: 'NV CTXH / Tư vấn viên',
    notePlaceholder: 'Ghi chú (tùy chọn)',
    mobileHint: 'Ứng dụng chạy trên trình duyệt, thân thiện di động. Dữ liệu chỉ lưu trên thiết bị cho đến khi bạn tải Excel.',
    exportTitle: 'BẢNG ĐÁNH GIÁ NĂNG LỰC TÌM KIẾM VIỆC LÀM CHO NKT',
    sheetName: 'Danh_gia',
    tableHeader: ['Nhóm tiêu chí', 'Tiêu chí', 'Điểm (1-5)', 'Ghi chú'],
    classes: [
      [80, 'Năng lực cao – Tự tìm và giữ việc'],
      [60, 'Năng lực khá – Cần hỗ trợ một số khâu'],
      [40, 'Năng lực trung bình – Cần hỗ trợ toàn diện'],
      [0,  'Năng lực thấp – Cần hỗ trợ chuyên sâu'],
    ],
    langLabel: 'Ngôn ngữ',
  },
  en: {
    appTitle: 'Job Search Ability Assessment (PWD)',
    infoTitle: '1) Assessee Information',
    name: 'Full name',
    phone: 'Phone number',
    evaluator: 'Assessor',
    date: 'Assessment date',
    scoringTitle: '2) Score by criteria',
    resultTitle: '3) Result',
    totalLabel: 'Total score',
    classifyLabel: 'Classification',
    exportBtn: 'Export Excel',
    resetBtn: 'Reset scores',
    placeholderName: 'John Doe',
    placeholderPhone: '090...',
    placeholderEvaluator: 'Social worker / Counselor',
    notePlaceholder: 'Notes (optional)',
    mobileHint: 'Mobile-friendly web app. Data stays on device until you export to Excel.',
    exportTitle: 'JOB SEARCH ABILITY ASSESSMENT (PWD)',
    sheetName: 'Assessment',
    tableHeader: ['Section','Criterion','Score (1-5)','Notes'],
    classes: [
      [80, 'High ability – Can find & retain work'],
      [60, 'Good – Needs some support'],
      [40, 'Average – Needs comprehensive support'],
      [0,  'Low – Needs intensive support'],
    ],
    langLabel: 'Language',
  }
}

function makeInitialScores() {
  const s = {}
  SECTIONS.forEach(sec => sec.items.forEach(it => { s[`${sec.id}__${it.id}`] = '' }))
  return s
}

export default function App() {
  const [lang, setLang] = useState('vi')
  const t = I18N[lang]

  const [info, setInfo] = useState({ name: '', phone: '', evaluator: '', date: new Date().toISOString().slice(0,10) })
  const [scores, setScores] = useState(() => makeInitialScores())
  const [notes, setNotes] = useState({})

  const total = useMemo(() => {
    return Object.values(scores).reduce((acc, v) => acc + (parseInt(v) || 0), 0)
  }, [scores])

  function classify(sum) {
    for (const [min, label] of t.classes) {
      if (sum >= min) return label
    }
    return t.classes[t.classes.length - 1][1]
  }

  const classification = useMemo(() => classify(total), [total, lang])

  function updateScore(key, value) {
    setScores(prev => ({ ...prev, [key]: value }))
  }
  function updateNote(key, value) {
    setNotes(prev => ({ ...prev, [key]: value }))
  }
  function resetAll() {
    setScores(makeInitialScores())
    setNotes({})
  }

  function exportExcel() {
    const rows = []
    rows.push([t.exportTitle])
    rows.push([])
    rows.push([t.name, info.name, t.phone, info.phone, t.evaluator, info.evaluator, t.date, info.date])
    rows.push([])
    rows.push(t.tableHeader)

    SECTIONS.forEach(sec => {
      const secTitle = lang === 'vi' ? sec.viTitle : sec.enTitle
      sec.items.forEach((it, idx) => {
        const key = `${sec.id}__${it.id}`
        const label = lang === 'vi' ? it.vi : it.en
        rows.push([idx === 0 ? secTitle : '', label, scores[key] || '', notes[key] || ''])
      })
    })

    rows.push([])
    rows.push([t.totalLabel, total, t.classifyLabel, classification])

    const wb = XLSX.utils.book_new()
    const ws = XLSX.utils.aoa_to_sheet(rows)
    XLSX.utils.book_append_sheet(wb, ws, t.sheetName)
    const filename = lang === 'vi' ? `Danh_gia_tim_viec_NKT_${info.name || 'khach'}.xlsx` : `Job_Search_Ability_${info.name || 'guest'}.xlsx`
    XLSX.writeFile(wb, filename)
  }

  return (
    <div className="min-h-screen bg-gray-50">
      <header className="sticky top-0 z-10 bg-white border-b">
        <div className="max-w-4xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
          <div className="font-semibold text-lg">{t.appTitle}</div>
          <div className="flex items-center gap-2 text-sm">
            <Globe className="w-4 h-4" />
            <select className="select" value={lang} onChange={(e) => setLang(e.target.value)}>
              <option value="vi">Tiếng Việt</option>
              <option value="en">English</option>
            </select>
          </div>
        </div>
      </header>

      <main className="max-w-4xl mx-auto p-4 space-y-6">
        <Card>
          <CardHeader><CardTitle>{t.infoTitle}</CardTitle></CardHeader>
          <CardContent className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div>
              <div className="small mb-1">{t.name}</div>
              <Input value={info.name} onChange={(e) => setInfo({ ...info, name: e.target.value })} placeholder={t.placeholderName} />
            </div>
            <div>
              <div className="small mb-1">{t.phone}</div>
              <Input value={info.phone} onChange={(e) => setInfo({ ...info, phone: e.target.value })} placeholder={t.placeholderPhone} />
            </div>
            <div>
              <div className="small mb-1">{t.evaluator}</div>
              <Input value={info.evaluator} onChange={(e) => setInfo({ ...info, evaluator: e.target.value })} placeholder={t.placeholderEvaluator} />
            </div>
            <div>
              <div className="small mb-1">{t.date}</div>
              <Input type="date" value={info.date} onChange={(e) => setInfo({ ...info, date: e.target.value })} />
            </div>
          </CardContent>
        </Card>

        <Card>
          <CardHeader><CardTitle>{t.scoringTitle}</CardTitle></CardHeader>
          <CardContent className="space-y-6">
            {SECTIONS.map(sec => (
              <section key={sec.id} className="bg-white rounded-2xl border p-3 md:p-4">
                <h3 className="font-semibold mb-3">{lang === 'vi' ? sec.viTitle : sec.enTitle}</h3>
                <div className="space-y-3">
                  {sec.items.map(it => {
                    const key = `${sec.id}__${it.id}`
                    return (
                      <div key={key} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-center">
                        <div className="md:col-span-6 lg:col-span-7 text-sm">{lang === 'vi' ? it.vi : it.en}</div>
                        <div className="md:col-span-3 lg:col-span-2">
                          <Select value={scores[key] || ''} onValueChange={(v) => updateScore(key, v)}>
                            <option value="">—</option>
                            <option value="1">1</option>
                            <option value="2">2</option>
                            <option value="3">3</option>
                            <option value="4">4</option>
                            <option value="5">5</option>
                          </Select>
                        </div>
                        <div className="md:col-span-3 lg:col-span-3">
                          <Input placeholder={t.notePlaceholder} value={notes[key] || ''} onChange={(e) => updateNote(key, e.target.value)} />
                        </div>
                      </div>
                    )
                  })}
                </div>
              </section>
            ))}
          </CardContent>
        </Card>

        <Card>
          <CardHeader><CardTitle>{t.resultTitle}</CardTitle></CardHeader>
          <CardContent>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 items-center">
              <motion.div initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} className="p-4 rounded-2xl bg-gray-100 border">
                <div className="small">{t.totalLabel}</div>
                <div className="text-3xl font-bold">{total}</div>
              </motion.div>
              <motion.div initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} className="p-4 rounded-2xl border md:col-span-2"
                style={{ backgroundColor: total >= 80 ? '#ecfeff' : total >= 60 ? '#f0fdf4' : total >= 40 ? '#fff7ed' : '#fef2f2' }}>
                <div className="small">{t.classifyLabel}</div>
                <div className="text-lg font-semibold inline-flex items-center gap-2">
                  <CheckCircle2 className="w-5 h-5" /> {classification}
                </div>
              </motion.div>
            </div>

            <div className="mt-4 flex flex-wrap gap-3">
              <Button onClick={exportExcel} className="flex items-center gap-2"><Download className="w-4 h-4" />{t.exportBtn}</Button>
              <Button variant="secondary" onClick={resetAll} className="flex items-center gap-2"><RefreshCcw className="w-4 h-4" />{t.resetBtn}</Button>
            </div>

            <p className="text-xs text-gray-500 mt-3">{t.mobileHint}</p>
          </CardContent>
        </Card>
      </main>
    </div>
