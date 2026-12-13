<script setup>
import { computed, ref } from 'vue'
import { Bar } from 'vue-chartjs'
import { Chart as ChartJS, BarElement, CategoryScale, LinearScale, Tooltip, Legend } from 'chart.js'
import * as XLSX from 'xlsx'
import jsPDF from 'jspdf'
import autoTable from 'jspdf-autotable'
import { Activity, ArrowRight, ArrowUpRight, Calculator, CheckCircle2, CircleHelp, Download, FileSpreadsheet, FileText, RefreshCw, ShieldCheck, Sparkles, Users, Zap } from 'lucide-vue-next'

ChartJS.register(BarElement, CategoryScale, LinearScale, Tooltip, Legend)

const gymName = ref('My Fitness Business')
const inputs = ref({
  enquiries: 100,
  currentConversion: 20,
  targetConversion: 30,
  avgFee: 2000,
  expiring: 40,
  currentRenewal: 55,
  targetRenewal: 75
})
const fileRef = ref(null)
const importedFile = ref('')
const showNotes = ref(false)
const toast = ref('')
let toastTimer

const money = value => new Intl.NumberFormat('en-IN', {
  style: 'currency', currency: 'INR', maximumFractionDigits: 0
}).format(Number.isFinite(value) ? value : 0)
const number = value => new Intl.NumberFormat('en-IN', { maximumFractionDigits: 1 }).format(value)
const clean = value => Math.max(0, Number(value) || 0)

const result = computed(() => {
  const x = inputs.value
  const enquiryGap = Math.max(0, Math.min(100, clean(x.targetConversion)) - Math.min(100, clean(x.currentConversion)))
  const renewalGap = Math.max(0, Math.min(100, clean(x.targetRenewal)) - Math.min(100, clean(x.currentRenewal)))
  const extraMembers = clean(x.enquiries) * enquiryGap / 100
  const extraRenewals = clean(x.expiring) * renewalGap / 100
  const enquiryRevenue = extraMembers * clean(x.avgFee)
  const renewalRevenue = extraRenewals * clean(x.avgFee)
  const monthly = enquiryRevenue + renewalRevenue
  return { extraMembers, extraRenewals, enquiryRevenue, renewalRevenue, monthly, annual: monthly * 12 }
})

const chartData = computed(() => ({
  labels: ['Enquiry conversion', 'Membership renewals'],
  datasets: [{
    label: 'Estimated opportunity',
    data: [result.value.enquiryRevenue, result.value.renewalRevenue],
    backgroundColor: ['#16a477', '#6b8de3'],
    borderRadius: 9,
    borderSkipped: false,
    barThickness: 38
  }]
}))
const chartOptions = {
  responsive: true, maintainAspectRatio: false,
  plugins: {
    legend: { display: false },
    tooltip: { callbacks: { label: context => ' ' + money(context.raw) } }
  },
  scales: {
    x: { grid: { display: false }, ticks: { color: '#64748b', font: { weight: 600 } } },
    y: {
      beginAtZero: true, grid: { color: '#edf1f6' },
      ticks: { color: '#8190a5', callback: value => value >= 100000 ? '₹' + (value / 100000).toFixed(1) + 'L' : '₹' + (value / 1000).toFixed(0) + 'k' }
    }
  }
}

function notify(message) {
  toast.value = message
  clearTimeout(toastTimer)
  toastTimer = setTimeout(() => { toast.value = '' }, 3000)
}
function resetCalculator() {
  inputs.value = { enquiries: 100, currentConversion: 20, targetConversion: 30, avgFee: 2000, expiring: 40, currentRenewal: 55, targetRenewal: 75 }
  gymName.value = 'My Fitness Business'
  importedFile.value = ''
  notify('Calculator reset.')
}
function downloadExcelTemplate() {
  const rows = [
    ['Gym Revenue Leakage Calculator — Input Template', 'Value'],
    ['Gym name', gymName.value],
    ['Monthly new enquiries', inputs.value.enquiries],
    ['Current enquiry conversion rate (%)', inputs.value.currentConversion],
    ['Target enquiry conversion rate (%)', inputs.value.targetConversion],
    ['Average first-month membership fee (INR)', inputs.value.avgFee],
    ['Memberships expiring this month', inputs.value.expiring],
    ['Current renewal rate (%)', inputs.value.currentRenewal],
    ['Target renewal rate (%)', inputs.value.targetRenewal]
  ]
  const workbook = XLSX.utils.book_new()
  const sheet = XLSX.utils.aoa_to_sheet(rows)
  sheet['!cols'] = [{ wch: 48 }, { wch: 24 }]
  XLSX.utils.book_append_sheet(workbook, sheet, 'Gym Inputs')
  XLSX.writeFile(workbook, 'gym-revenue-leakage-inputs.xlsx')
}
function normaliseKey(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '')
}
function importExcel(event) {
  const file = event.target.files && event.target.files[0]
  if (!file) return
  const reader = new FileReader()
  reader.onload = loadEvent => {
    try {
      const workbook = XLSX.read(loadEvent.target.result, { type: 'array' })
      const sheet = workbook.Sheets[workbook.SheetNames[0]]
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' })
      const aliases = {
        enquiries: ['monthlynewenquiries', 'newenquiriespermonth', 'enquiries', 'leads'],
        currentConversion: ['currentenquiryconversionrate', 'currentconversion', 'conversionrate'],
        targetConversion: ['targetenquiryconversionrate', 'targetconversion'],
        avgFee: ['averagefirstmonthmembershipfeeinr', 'averagemembershipfee', 'avgfee', 'membershipfee'],
        expiring: ['membershipsexpiringthismonth', 'expiringmembers', 'memberships_expiring'],
        currentRenewal: ['currentrenewalrate', 'renewalrate'],
        targetRenewal: ['targetrenewalrate']
      }
      const imported = {}
      rows.forEach(row => {
        if (row.length < 2) return
        const key = normaliseKey(row[0])
        if (key === 'gymname' && row[1]) gymName.value = String(row[1])
        const match = Object.entries(aliases).find(([, names]) => names.includes(key))
        if (match && row[1] !== '' && Number.isFinite(Number(row[1]))) imported[match[0]] = Number(row[1])
      })
      if (!Object.keys(imported).length) throw new Error('No recognised input rows. Download and use the Excel template.')
      inputs.value = { ...inputs.value, ...imported }
      importedFile.value = file.name
      notify('Imported ' + Object.keys(imported).length + ' values successfully.')
    } catch (error) {
      notify(error.message || 'Unable to read this file.')
    }
    event.target.value = ''
  }
  reader.readAsArrayBuffer(file)
}
function exportPdf() {
  const doc = new jsPDF({ unit: 'mm', format: 'a4' })
  const pageWidth = doc.internal.pageSize.getWidth()
  doc.setFillColor(16, 27, 45)
  doc.rect(0, 0, pageWidth, 43, 'F')
  doc.setTextColor(255, 255, 255)
  doc.setFont('helvetica', 'bold')
  doc.setFontSize(17)
  doc.text('GYM REVENUE LEAKAGE REPORT', 15, 19)
  doc.setFont('helvetica', 'normal')
  doc.setFontSize(9)
  doc.text(gymName.value + '  •  Generated ' + new Date().toLocaleDateString('en-IN'), 15, 29)
  doc.setTextColor(28, 42, 62)
  doc.setFont('helvetica', 'bold')
  doc.setFontSize(10)
  doc.text('ESTIMATED MONTHLY REVENUE OPPORTUNITY', 15, 56)
  doc.setFontSize(23)
  doc.setTextColor(35, 137, 102)
  doc.text(money(result.value.monthly), 15, 68)
  doc.setFont('helvetica', 'normal')
  doc.setFontSize(9)
  doc.setTextColor(95, 108, 126)
  doc.text('Illustrative annualised opportunity: ' + money(result.value.annual), 15, 76)
  autoTable(doc, {
    startY: 87,
    head: [['Metric', 'Your inputs', 'Estimated opportunity']],
    body: [
      ['New enquiries per month', number(clean(inputs.value.enquiries)), number(result.value.extraMembers) + ' additional members'],
      ['Conversion rate (current → target)', inputs.value.currentConversion + '% → ' + inputs.value.targetConversion + '%', money(result.value.enquiryRevenue)],
      ['Memberships expiring this month', number(clean(inputs.value.expiring)), number(result.value.extraRenewals) + ' additional renewals'],
      ['Renewal rate (current → target)', inputs.value.currentRenewal + '% → ' + inputs.value.targetRenewal + '%', money(result.value.renewalRevenue)],
      ['Average first-month membership fee', money(clean(inputs.value.avgFee)), '—']
    ],
    styles: { fontSize: 9, cellPadding: 3.5 },
    headStyles: { fillColor: [28, 48, 73] },
    alternateRowStyles: { fillColor: [244, 247, 251] }
  })
  const y = doc.lastAutoTable.finalY + 13
  doc.setFont('helvetica', 'bold')
  doc.setFontSize(10)
  doc.setTextColor(28, 42, 62)
  doc.text('How to interpret this estimate', 15, y)
  doc.setFont('helvetica', 'normal')
  doc.setFontSize(9)
  doc.setTextColor(90, 103, 120)
  const note = 'This estimate represents potential additional first-month membership revenue if your gym reaches the target enquiry conversion and renewal rates entered. It is not guaranteed revenue, recurring revenue or profit. Actual results depend on lead quality, pricing, capacity, follow-up and member experience.'
  doc.text(doc.splitTextToSize(note, pageWidth - 30), 15, y + 7)
  doc.setFillColor(238, 246, 242)
  doc.roundedRect(15, y + 29, pageWidth - 30, 22, 3, 3, 'F')
  doc.setTextColor(34, 112, 84)
  doc.setFont('helvetica', 'bold')
  doc.text('NEXT STEP', 20, y + 38)
  doc.setFont('helvetica', 'normal')
  doc.setTextColor(57, 78, 91)
  doc.text('Explore an AI-powered follow-up system for enquiries, renewals and member re-engagement.', 20, y + 45)
  doc.save('gym-revenue-leakage-report.pdf')
  notify('Your PDF report is ready.')
}

const inputGroups = [
  {
    title: 'Enquiry conversion', icon: Users,
    items: [
      { key: 'enquiries', label: 'New enquiries per month', suffix: 'leads', min: 0, step: 1 },
      { key: 'currentConversion', label: 'Current conversion rate', suffix: '%', min: 0, max: 100, step: 1 },
      { key: 'targetConversion', label: 'Target conversion rate', suffix: '%', min: 0, max: 100, step: 1 }
    ]
  },
  {
    title: 'Membership renewals', icon: RefreshCw,
    items: [
      { key: 'expiring', label: 'Memberships expiring this month', suffix: 'members', min: 0, step: 1 },
      { key: 'currentRenewal', label: 'Current renewal rate', suffix: '%', min: 0, max: 100, step: 1 },
      { key: 'targetRenewal', label: 'Target renewal rate', suffix: '%', min: 0, max: 100, step: 1 }
    ]
  }
]
</script>

<template>
  <div class="min-h-screen bg-[#f4f7fb]">
    <header class="relative overflow-hidden bg-[#101b2d] text-white">
      <div class="absolute -right-24 -top-44 h-[430px] w-[430px] rounded-full border border-white/10"></div>
      <div class="absolute right-16 -top-24 h-[320px] w-[320px] rounded-full border border-white/10"></div>
      <div class="relative mx-auto max-w-7xl px-5 pb-14 pt-6 md:px-8 md:pb-20">
        <nav class="flex items-center justify-between">
          <div class="flex items-center gap-3">
            <div class="grid h-10 w-10 place-items-center rounded-xl bg-emerald-400 text-[#102338]"><Activity :size="22" stroke-width="2.7" /></div>
            <div><div class="font-display text-sm font-extrabold tracking-wide">FITNESS BUSINESS TOOLS</div><div class="text-[10px] tracking-[.22em] text-slate-400">GROW SMARTER</div></div>
          </div>
          <div class="hidden items-center gap-2 rounded-full border border-white/15 px-3 py-2 text-xs text-slate-300 sm:flex"><ShieldCheck :size="14" class="text-emerald-300" /> Free calculator · No sign-up required</div>
        </nav>
        <div class="mt-14 max-w-3xl md:mt-16">
          <div class="mb-5 inline-flex items-center gap-2 rounded-full border border-emerald-300/25 bg-emerald-300/10 px-3 py-1.5 text-xs font-semibold text-emerald-200"><Sparkles :size="14" /> THE GYM OWNER'S REVENUE CHECKUP</div>
          <h1 class="font-display text-4xl font-extrabold leading-[1.12] tracking-tight md:text-6xl">How much revenue is your gym <span class="text-emerald-300">leaving on the table?</span></h1>
          <p class="mt-5 max-w-2xl text-base leading-7 text-slate-300 md:text-lg">A simple 2-minute checkup to uncover potential revenue opportunities hidden in missed enquiries and membership renewals.</p>
          <div class="mt-8 flex flex-wrap items-center gap-x-6 gap-y-3 text-sm text-slate-300">
            <span class="flex items-center gap-2"><CheckCircle2 :size="16" class="text-emerald-300" /> Instant calculation</span>
            <span class="flex items-center gap-2"><CheckCircle2 :size="16" class="text-emerald-300" /> Downloadable PDF report</span>
            <span class="flex items-center gap-2"><CheckCircle2 :size="16" class="text-emerald-300" /> Import Excel data</span>
          </div>
        </div>
      </div>
    </header>

    <main class="mx-auto -mt-7 max-w-7xl px-5 pb-16 md:px-8">
      <div class="grid gap-6 lg:grid-cols-[1.02fr_.98fr]">
        <section class="soft-shadow rounded-3xl border border-slate-200/80 bg-white p-5 md:p-7">
          <div class="flex flex-wrap items-start justify-between gap-4">
            <div><div class="flex items-center gap-2 text-xs font-bold uppercase tracking-[.14em] text-emerald-700"><Calculator :size="15" /> Revenue checkup</div><h2 class="font-display mt-2 text-2xl font-extrabold text-[#172338]">Enter your gym numbers</h2><p class="mt-1 text-sm text-slate-500">Use your average month. Estimates update instantly.</p></div>
            <div class="rounded-xl bg-slate-100 p-2.5 text-slate-500"><Activity :size="22" /></div>
          </div>
          <div class="mt-6"><label class="label">Gym / business name</label><input v-model="gymName" class="field" placeholder="e.g. Your Fitness Studio" maxlength="80" /></div>
          <div class="mt-6 grid gap-5 sm:grid-cols-2">
            <div v-for="group in inputGroups" :key="group.title" class="rounded-2xl border border-slate-200 p-4">
              <div class="mb-4 flex items-center gap-2 font-display text-sm font-extrabold text-[#203149]"><component :is="group.icon" :size="17" class="text-emerald-700" />{{ group.title }}</div>
              <div v-for="item in group.items" :key="item.key" class="mb-4 last:mb-0">
                <label class="label">{{ item.label }}</label>
                <div class="relative"><input v-model.number="inputs[item.key]" type="number" :min="item.min" :max="item.max" :step="item.step" class="field pr-20" /><span class="absolute right-3 top-1/2 -translate-y-1/2 text-xs font-semibold text-slate-400">{{ item.suffix }}</span></div>
              </div>
            </div>
          </div>
          <div class="mt-5 rounded-2xl border border-slate-200 bg-slate-50 p-4">
            <div class="flex flex-wrap items-center justify-between gap-3">
              <div><div class="font-display text-sm font-extrabold text-[#203149]">Average membership value</div><p class="mt-1 text-xs text-slate-500">Average first-month revenue collected per new or renewing member.</p></div>
              <div class="relative w-44"><span class="absolute left-3 top-1/2 -translate-y-1/2 text-sm text-slate-400">₹</span><input v-model.number="inputs.avgFee" type="number" min="0" step="100" class="field pl-8" /></div>
            </div>
          </div>
          <div class="mt-5 flex flex-wrap items-center justify-between gap-3">
            <div class="flex flex-wrap gap-2">
              <button @click="downloadExcelTemplate" class="inline-flex items-center gap-2 rounded-xl border border-slate-200 px-3 py-2.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"><FileSpreadsheet :size="15" /> Excel template</button>
              <button @click="fileRef?.click()" class="inline-flex items-center gap-2 rounded-xl border border-slate-200 px-3 py-2.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"><Download :size="15" /> Import Excel</button>
              <input ref="fileRef" type="file" accept=".xlsx,.xls,.csv" class="hidden" @change="importExcel" />
            </div>
            <button @click="resetCalculator" class="inline-flex items-center gap-1.5 px-2 py-2 text-xs font-semibold text-slate-400 hover:text-slate-700"><RefreshCw :size="13" /> Reset</button>
          </div>
          <p v-if="importedFile" class="mt-2 text-xs text-emerald-700">Imported: {{ importedFile }}</p>
          <p class="mt-4 text-[11px] leading-5 text-slate-400">Enter percentages as whole numbers (e.g. 25 for 25%). Use realistic targets at or above your current rates.</p>
        </section>

        <section class="space-y-5">
          <div class="soft-shadow overflow-hidden rounded-3xl bg-[#14243a] p-6 text-white md:p-7">
            <div class="flex items-center justify-between"><div class="text-xs font-bold uppercase tracking-[.14em] text-emerald-200">Your revenue opportunity</div><div class="rounded-xl bg-white/10 p-2.5"><ArrowUpRight :size="20" class="text-emerald-300" /></div></div>
            <div class="mt-5 font-display text-4xl font-extrabold tracking-tight md:text-5xl">{{ money(result.monthly) }}</div>
            <div class="mt-2 text-sm text-slate-300">Estimated additional first-month membership revenue per month</div>
            <div class="mt-6 grid grid-cols-2 gap-3">
              <div class="rounded-2xl border border-white/10 bg-white/[.06] p-4"><div class="text-xs text-slate-400">Annualised opportunity</div><div class="mt-2 font-display text-xl font-bold text-white">{{ money(result.annual) }}</div></div>
              <div class="rounded-2xl border border-white/10 bg-white/[.06] p-4"><div class="text-xs text-slate-400">Additional members</div><div class="mt-2 font-display text-xl font-bold text-white">{{ number(result.extraMembers + result.extraRenewals) }}</div></div>
            </div>
            <button @click="exportPdf" class="mt-6 flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-400 px-4 py-3.5 text-sm font-extrabold text-[#102338] transition hover:bg-emerald-300"><FileText :size="17" /> Download my revenue report <ArrowRight :size="16" /></button>
            <p class="mt-3 text-center text-[10px] text-slate-400">PDF report · Ready to save or share</p>
          </div>
          <div class="soft-shadow rounded-3xl border border-slate-200/80 bg-white p-5 md:p-6">
            <div class="flex items-start justify-between gap-3"><div><h3 class="font-display text-lg font-extrabold text-[#172338]">Where could the opportunity be?</h3><p class="mt-1 text-xs text-slate-500">Estimated contribution by business area</p></div><div class="rounded-lg bg-emerald-50 p-2 text-emerald-700"><Activity :size="18" /></div></div>
            <div class="mt-4 h-52"><Bar :data="chartData" :options="chartOptions" /></div>
            <div class="mt-4 grid gap-3 sm:grid-cols-2">
              <div class="rounded-xl bg-emerald-50/80 p-3"><div class="text-xs font-semibold text-emerald-800">Enquiry conversion</div><div class="mt-1 font-display text-xl font-extrabold text-[#172338]">{{ money(result.enquiryRevenue) }}</div><div class="mt-1 text-[11px] text-slate-500">{{ number(result.extraMembers) }} potential additional members</div></div>
              <div class="rounded-xl bg-blue-50/80 p-3"><div class="text-xs font-semibold text-blue-800">Membership renewals</div><div class="mt-1 font-display text-xl font-extrabold text-[#172338]">{{ money(result.renewalRevenue) }}</div><div class="mt-1 text-[11px] text-slate-500">{{ number(result.extraRenewals) }} potential additional renewals</div></div>
            </div>
          </div>
        </section>
      </div>

      <section class="mt-7 grid gap-4 md:grid-cols-3">
        <div class="rounded-2xl border border-slate-200 bg-white p-5"><div class="mb-3 grid h-9 w-9 place-items-center rounded-xl bg-emerald-50 text-emerald-700"><Users :size="18" /></div><h3 class="font-display font-extrabold">Capture more enquiries</h3><p class="mt-1 text-sm leading-6 text-slate-500">Respond quickly, follow up consistently and help more prospects take the next step.</p></div>
        <div class="rounded-2xl border border-slate-200 bg-white p-5"><div class="mb-3 grid h-9 w-9 place-items-center rounded-xl bg-blue-50 text-blue-700"><RefreshCw :size="18" /></div><h3 class="font-display font-extrabold">Improve renewals</h3><p class="mt-1 text-sm leading-6 text-slate-500">Spot upcoming expiries early and create a consistent member renewal process.</p></div>
        <div class="rounded-2xl border border-slate-200 bg-white p-5"><div class="mb-3 grid h-9 w-9 place-items-center rounded-xl bg-amber-50 text-amber-700"><Zap :size="18" /></div><h3 class="font-display font-extrabold">Automate follow-ups</h3><p class="mt-1 text-sm leading-6 text-slate-500">Use automation to reduce manual chasing and keep your team focused on members.</p></div>
      </section>

      <section class="mt-7 rounded-3xl border border-emerald-100 bg-gradient-to-r from-[#eaf7f1] to-[#f4f8ff] p-6 md:flex md:items-center md:justify-between md:p-8">
        <div class="max-w-2xl"><div class="inline-flex items-center gap-2 text-xs font-extrabold uppercase tracking-[.12em] text-emerald-800"><Sparkles :size="14" /> Turn insight into action</div><h2 class="font-display mt-2 text-2xl font-extrabold text-[#172338]">What if your gym followed up automatically?</h2><p class="mt-2 text-sm leading-6 text-slate-600">Explore how an AI-powered gym follow-up system can help respond to enquiries, remind members about renewals and flag inactive members for your team.</p></div>
        <a href="https://wa.me/?text=I%27d%20like%20to%20know%20how%20AI%20automation%20can%20help%20my%20gym." target="_blank" rel="noopener" class="mt-5 inline-flex shrink-0 items-center justify-center gap-2 rounded-xl bg-[#14243a] px-5 py-3.5 text-sm font-bold text-white transition hover:bg-[#203b5d] md:mt-0">Explore AI automation <ArrowRight :size="16" /></a>
      </section>

      <footer class="mt-8 flex flex-col items-start justify-between gap-3 border-t border-slate-200 pt-5 text-xs text-slate-400 sm:flex-row sm:items-center">
        <div>© {{ new Date().getFullYear() }} Fitness Business Tools · Built for independent gym owners</div>
        <button @click="showNotes = !showNotes" class="inline-flex items-center gap-1.5 font-semibold text-slate-500 hover:text-slate-800"><CircleHelp :size="14" /> Calculation notes</button>
      </footer>
      <div v-if="showNotes" class="mt-3 rounded-xl border border-slate-200 bg-white p-4 text-xs leading-6 text-slate-500"><strong class="text-slate-700">Method:</strong> Additional enquiry members = monthly enquiries × (target conversion − current conversion). Additional renewals = expiring memberships × (target renewal − current renewal). Each is multiplied by the average first-month membership value. Negative gaps are treated as zero. Annualised opportunity multiplies this monthly estimate by 12; it is illustrative, not a forecast. It does not calculate profit, lifetime value, taxes or operating costs.</div>
    </main>
    <Transition enter-active-class="transition duration-200" enter-from-class="opacity-0 translate-y-2" enter-to-class="opacity-100 translate-y-0" leave-active-class="transition duration-150" leave-from-class="opacity-100" leave-to-class="opacity-0"><div v-if="toast" class="fixed bottom-5 left-1/2 z-50 -translate-x-1/2 rounded-xl bg-[#14243a] px-5 py-3 text-sm font-semibold text-white shadow-xl">{{ toast }}</div></Transition>
  </div>
</template>
