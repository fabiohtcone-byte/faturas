import React, { useState, useMemo } from "react";
import {
  PieChart,
  Pie,
  Cell,
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
} from "recharts";
import { X, RotateCcw } from "lucide-react";

interface BillLike {
  id?: string;
  uc: string;
  mesReferencia: string;
  anoLeitura: string;
  status: string;
  concessionaria?: string;
  cidade?: string;
  gerencia?: string;
  locin?: string;
  valorDemandaPotenciaAtivaUltrapPonta?: string;
  valorDemandaPotenciaAtivaUltrapFPonta?: string;
  valorEnergiaReativaExcedPonta?: string;
  valorEnergiaReativaExcedFPonta?: string;
  valorDemandaPotenciaNaoConsumidaPonta?: string;
  valorDemandaPotenciaNaoConsumidaFPonta?: string;
  demandaPontaKW?: string;
  demandaForaPontaKW?: string;
  demandaPotenciaMedidaPonta?: string;
  demandaPotenciaMedidaForaPonta?: string;
  valorTotal?: string;
}

interface AlarmesPerdaFinanceiraProps {
  bills: BillLike[];
  getCidade: (uc: string, fallback?: string) => string;
  getGerencia: (uc: string) => string;
  getLocin: (uc: string) => string;
  formatMonth: (m: string) => string;
  parseValue: (val: any) => number;
}

type SeverityLevel = "alta" | "media" | "baixa";
type IsolatedLossCategory = "all" | "demandaOciosa" | "reativoExcedente" | "ultrapassagem";

interface IndividualAlarm {
  tipo: "ultrapassagem" | "fator de potencia" | "demanda ociosa";
  categoryKey: Exclude<IsolatedLossCategory, "all">;
  severidade: SeverityLevel;
  competenciasCount: number;
  totalCompetencias: number;
  valor: number;
  valorPonta: number;
  valorFPonta: number;
  detalhe: string;
}

interface MonthlyLossEntry {
  keyNum: number;
  label: string; // MM/YYYY
  demandaOciosa: number;
  demandaOciosaPonta: number;
  demandaOciosaFPonta: number;
  reativoExcedente: number;
  reativoPonta: number;
  reativoFPonta: number;
  ultrapassagem: number;
  ultrapPonta: number;
  ultrapFPonta: number;
  total: number;
}

interface UcAlarmRecord {
  uc: string;
  gerencia: string;
  cidade: string;
  concessionaria: string;
  severidade: SeverityLevel;
  alertasCount: number;
  tiposStr: string;
  valorEmRisco: number;
  detalheStr: string;
  alarms: IndividualAlarm[];
  monthlySeries: MonthlyLossEntry[];
  mesesComPerda: number;
  totalCompetencias: number;
  recorrenciaPct: number;
  recomendacao: string;
}

const MONTH_NAME_TO_NUMBER: Record<string, number> = {
  janeiro: 1,
  jan: 1,
  "01": 1,
  "1": 1,
  fevereiro: 2,
  fev: 2,
  "02": 2,
  "2": 2,
  marco: 3,
  março: 3,
  mar: 3,
  "03": 3,
  "3": 3,
  abril: 4,
  abr: 4,
  "04": 4,
  "4": 4,
  maio: 5,
  mai: 5,
  "05": 5,
  "5": 5,
  junho: 6,
  jun: 6,
  "06": 6,
  "6": 6,
  julho: 7,
  jul: 7,
  "07": 7,
  "7": 7,
  agosto: 8,
  ago: 8,
  "08": 8,
  "8": 8,
  setembro: 9,
  set: 9,
  "09": 9,
  "9": 9,
  outubro: 10,
  out: 10,
  "10": 10,
  novembro: 11,
  nov: 11,
  "11": 11,
  dezembro: 12,
  dez: 12,
  "12": 12,
};

const MONTH_OPTIONS = [
  { value: "1", label: "JANEIRO" },
  { value: "2", label: "FEVEREIRO" },
  { value: "3", label: "MARÇO" },
  { value: "4", label: "ABRIL" },
  { value: "5", label: "MAIO" },
  { value: "6", label: "JUNHO" },
  { value: "7", label: "JULHO" },
  { value: "8", label: "AGOSTO" },
  { value: "9", label: "SETEMBRO" },
  { value: "10", label: "OUTUBRO" },
  { value: "11", label: "NOVEMBRO" },
  { value: "12", label: "DEZEMBRO" },
];

const SEVERITY_COLORS: Record<SeverityLevel, string> = {
  alta: "#ef4444",
  media: "#f59e0b",
  baixa: "#94a3b8",
};

const LOSS_CATEGORY_META: Record<
  Exclude<IsolatedLossCategory, "all">,
  {
    key: Exclude<IsolatedLossCategory, "all">;
    label: string;
    shortTipo: "demanda ociosa" | "fator de potencia" | "ultrapassagem";
    color: string;
    badgeBg: string;
    badgeText: string;
    badgeBorder: string;
  }
> = {
  demandaOciosa: {
    key: "demandaOciosa",
    label: "Demanda ociosa",
    shortTipo: "demanda ociosa",
    color: "#f59e0b",
    badgeBg: "bg-amber-50",
    badgeText: "text-amber-700",
    badgeBorder: "border-amber-300",
  },
  reativoExcedente: {
    key: "reativoExcedente",
    label: "Reativo excedente",
    shortTipo: "fator de potencia",
    color: "#ef4444",
    badgeBg: "bg-red-50",
    badgeText: "text-red-700",
    badgeBorder: "border-red-300",
  },
  ultrapassagem: {
    key: "ultrapassagem",
    label: "Ultrapassagem",
    shortTipo: "ultrapassagem",
    color: "#7c3aed",
    badgeBg: "bg-purple-50",
    badgeText: "text-purple-700",
    badgeBorder: "border-purple-300",
  },
};

function extractMonthNumber(rawMonth: string): number {
  if (!rawMonth) return 0;
  const cleaned = String(rawMonth)
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");
  if (MONTH_NAME_TO_NUMBER[cleaned]) return MONTH_NAME_TO_NUMBER[cleaned];
  const slashParts = cleaned.split(/[\/\-]/);
  if (slashParts.length > 0 && MONTH_NAME_TO_NUMBER[slashParts[0]]) {
    return MONTH_NAME_TO_NUMBER[slashParts[0]];
  }
  const num = parseInt(cleaned, 10);
  return num >= 1 && num <= 12 ? num : 0;
}

function formatBRL(value: number): string {
  return value.toLocaleString("pt-BR", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function buildTwelveMonthsRange(
  anchorYear: number,
  anchorMonth: number
): Array<{ keyNum: number; year: number; month: number; label: string }> {
  const result: Array<{ keyNum: number; year: number; month: number; label: string }> = [];
  let y = anchorYear;
  let m = anchorMonth;
  for (let i = 0; i < 12; i++) {
    const keyNum = y * 100 + m;
    const label = `${String(m).padStart(2, "0")}/${y}`;
    result.unshift({ keyNum, year: y, month: m, label });
    m -= 1;
    if (m < 1) {
      m = 12;
      y -= 1;
    }
  }
  return result;
}

function buildRecomendacaoForAlarms(
  alarms: IndividualAlarm[],
  cidade: string,
  valorTotal: number
): string {
  if (alarms.length === 0) return "";
  const sortedAlarmsByValue = [...alarms].sort((a, b) => b.valor - a.valor);
  const sentences: string[] = [];

  sortedAlarmsByValue.forEach((al, idx) => {
    if (idx === 0) {
      if (al.tipo === "fator de potencia") {
        sentences.push(
          `Priorize imediatamente a correção do fator de potência da unidade de ${cidade}, pois a cobrança de energia reativa excedente ocorreu em ${al.competenciasCount} de ${al.totalCompetencias} competências e gerou perdas de R$ ${formatBRL(al.valor)}.`
        );
      } else if (al.tipo === "ultrapassagem") {
        sentences.push(
          `Priorize imediatamente a revisão da demanda contratada da unidade de ${cidade}, pois a cobrança de multa de ultrapassagem ocorreu em ${al.competenciasCount} de ${al.totalCompetencias} competências e gerou perdas de R$ ${formatBRL(al.valor)}.`
        );
      } else {
        sentences.push(
          `Priorize imediatamente a readequação da demanda contratada da unidade de ${cidade}, pois a cobrança de demanda ociosa ocorreu em ${al.competenciasCount} de ${al.totalCompetencias} competências e gerou perdas de R$ ${formatBRL(al.valor)}.`
        );
      }
    } else {
      if (al.tipo === "ultrapassagem") {
        sentences.push(
          `Ajuste em seguida a demanda contratada para eliminar as multas de ultrapassagem registradas em ${al.competenciasCount} de ${al.totalCompetencias} competências, que somaram R$ ${formatBRL(al.valor)}.`
        );
      } else if (al.tipo === "fator de potencia") {
        sentences.push(
          `Corrija em seguida o fator de potência para eliminar as cobranças de energia reativa excedente registradas em ${al.competenciasCount} de ${al.totalCompetencias} competências, que somaram R$ ${formatBRL(al.valor)}.`
        );
      } else {
        sentences.push(
          `Reduza em seguida a folga contratual para eliminar a demanda ociosa registrada em ${al.competenciasCount} de ${al.totalCompetencias} competências, que somou R$ ${formatBRL(al.valor)}.`
        );
      }
    }
  });

  sentences.push(
    `Execute essas ações com rapidez para estancar o prejuízo total de R$ ${formatBRL(valorTotal)} acumulado pela unidade.`
  );
  return sentences.join(" ");
}

// Custom Y-Axis Tick for the Top 10 Horizontal Bar Chart (renders 2 lines: UC on top, GERÊNCIA · CIDADE below)
const Top10YAxisTick = (props: any) => {
  const { x, y, payload } = props;
  const rawVal = String(payload?.value || "");
  const [ucPart, subPart] = rawVal.split("||");
  return (
    <g transform={`translate(${x},${y})`}>
      <text
        x={-8}
        y={-4}
        textAnchor="end"
        fill="#475569"
        fontSize={10}
        fontFamily="monospace"
        fontWeight={600}
      >
        {ucPart}
      </text>
      <text
        x={-8}
        y={8}
        textAnchor="end"
        fill="#64748b"
        fontSize={9}
        fontWeight={500}
      >
        {subPart}
      </text>
    </g>
  );
};

export const AlarmesPerdaFinanceira: React.FC<AlarmesPerdaFinanceiraProps> = ({
  bills,
  getCidade,
  getGerencia,
  parseValue,
}) => {
  const [searchUc, setSearchUc] = useState("");
  const [selectedGerencia, setSelectedGerencia] = useState("all");
  const [selectedYear, setSelectedYear] = useState("all");
  const [selectedMonth, setSelectedMonth] = useState("all");
  const [selectedConcessionaria, setSelectedConcessionaria] = useState("all");
  const [selectedSeverityFilter, setSelectedSeverityFilter] = useState<SeverityLevel | "all">("all");
  // Filtro de item isolado tanto na visão geral quanto no modal
  const [selectedMainCategory, setSelectedMainCategory] =
    useState<IsolatedLossCategory>("all");
  const [activeModalUc, setActiveModalUc] = useState<string | null>(null);
  const [modalIsolatedCategory, setModalIsolatedCategory] =
    useState<IsolatedLossCategory>("all");

  // Normalize completed bills with parsed month, year, concessionaria, gerencia, cidade, and losses (with Ponta / Fora Ponta detail)
  const normalizedBills = useMemo(() => {
    const list: Array<{
      uc: string;
      gerencia: string;
      cidade: string;
      concessionaria: string;
      year: number;
      month: number;
      keyNum: number;
      ultrapPonta: number;
      ultrapFPonta: number;
      ultrapassagem: number;
      reativoPonta: number;
      reativoFPonta: number;
      reativo: number;
      ociosaPonta: number;
      ociosaFPonta: number;
      demandaOciosa: number;
    }> = [];

    for (let i = 0; i < bills.length; i++) {
      const b = bills[i];
      if (!b || b.status !== "completed" || !b.uc) continue;

      const uc = String(b.uc).trim();
      if (!uc) continue;

      let year = parseInt(String(b.anoLeitura || ""), 10) || 0;
      const month = extractMonthNumber(b.mesReferencia);
      if (year === 0 && b.mesReferencia) {
        const match = String(b.mesReferencia).match(/(20\d\d)/);
        if (match) year = parseInt(match[1], 10);
      }
      if (year <= 0 || month <= 0) continue;

      const gerenciaRaw = getGerencia(uc);
      const gerencia =
        gerenciaRaw && gerenciaRaw !== "---"
          ? gerenciaRaw.toUpperCase()
          : (b.gerencia && b.gerencia !== "---" ? b.gerencia : "GERAL").toUpperCase();

      const cidadeRaw = getCidade(uc, b.cidade);
      const cidade =
        cidadeRaw && cidadeRaw !== "---" ? cidadeRaw.toUpperCase() : "N/A";

      const rawConc = (b.concessionaria || "").toUpperCase();
      const isElektro =
        rawConc.includes("ELEKTRO") ||
        rawConc.includes("NEOENERGIA") ||
        cidade.includes("TRES LAGOAS") ||
        cidade.includes("TRÊS LAGOAS") ||
        cidade.includes("PARANAIBA") ||
        cidade.includes("PARANAÍBA") ||
        cidade.includes("APARECIDA DO TABOADO") ||
        cidade.includes("CASSILANDIA") ||
        cidade.includes("CASSILÂNDIA");
      const concessionaria = isElektro ? "ELEKTRO" : "ENERGISA";

      const ultrapPonta = Math.max(
        0,
        parseValue(b.valorDemandaPotenciaAtivaUltrapPonta)
      );
      const ultrapFPonta = Math.max(
        0,
        parseValue(b.valorDemandaPotenciaAtivaUltrapFPonta)
      );
      const ultrapassagem = ultrapPonta + ultrapFPonta;

      const reativoPonta = Math.max(
        0,
        parseValue(b.valorEnergiaReativaExcedPonta)
      );
      const reativoFPonta = Math.max(
        0,
        parseValue(b.valorEnergiaReativaExcedFPonta)
      );
      const reativo = reativoPonta + reativoFPonta;

      const ociosaPonta = Math.max(
        0,
        parseValue(b.valorDemandaPotenciaNaoConsumidaPonta)
      );
      const ociosaFPonta = Math.max(
        0,
        parseValue(b.valorDemandaPotenciaNaoConsumidaFPonta)
      );
      const demandaOciosa = ociosaPonta + ociosaFPonta;

      list.push({
        uc,
        gerencia,
        cidade,
        concessionaria,
        year,
        month,
        keyNum: year * 100 + month,
        ultrapPonta,
        ultrapFPonta,
        ultrapassagem,
        reativoPonta,
        reativoFPonta,
        reativo,
        ociosaPonta,
        ociosaFPonta,
        demandaOciosa,
      });
    }

    return list;
  }, [bills, getCidade, getGerencia, parseValue]);

  // Filter options for dropdowns
  const filterOptions = useMemo(() => {
    const gerenciasSet = new Set<string>();
    const yearsSet = new Set<number>();
    const concSet = new Set<string>();

    for (let i = 0; i < normalizedBills.length; i++) {
      const item = normalizedBills[i];
      if (item.gerencia && item.gerencia !== "---") gerenciasSet.add(item.gerencia);
      if (item.year > 0) yearsSet.add(item.year);
      if (item.concessionaria) concSet.add(item.concessionaria);
    }

    return {
      gerencias: Array.from(gerenciasSet).sort(),
      years: Array.from(yearsSet).sort((a, b) => b - a),
      concessionarias: Array.from(concSet).sort(),
    };
  }, [normalizedBills]);

  // Compute 12-month alarm records per UC
  const ucAlarmRecords = useMemo(() => {
    if (normalizedBills.length === 0) return [] as UcAlarmRecord[];

    const preFiltered = normalizedBills.filter((b) => {
      if (selectedGerencia !== "all" && b.gerencia !== selectedGerencia) return false;
      if (selectedConcessionaria !== "all" && b.concessionaria !== selectedConcessionaria)
        return false;
      if (selectedYear !== "all" && String(b.year) !== selectedYear) return false;
      if (selectedMonth !== "all" && String(b.month) !== selectedMonth) return false;
      return true;
    });

    if (preFiltered.length === 0) return [] as UcAlarmRecord[];

    let maxKeyNum = 0;
    for (let i = 0; i < preFiltered.length; i++) {
      if (preFiltered[i].keyNum > maxKeyNum) {
        maxKeyNum = preFiltered[i].keyNum;
      }
    }
    const anchorYear = Math.floor(maxKeyNum / 100);
    const anchorMonth = maxKeyNum % 100;
    const twelveMonthsSlots = buildTwelveMonthsRange(anchorYear, anchorMonth);
    const minWindowKeyNum = twelveMonthsSlots[0].keyNum;
    const totalWindowCompetencias = 12;

    const ucMap = new Map<
      string,
      {
        uc: string;
        gerencia: string;
        cidade: string;
        concessionaria: string;
        byMonth: Map<
          number,
          {
            ultrapPonta: number;
            ultrapFPonta: number;
            ultrapassagem: number;
            reativoPonta: number;
            reativoFPonta: number;
            reativo: number;
            ociosaPonta: number;
            ociosaFPonta: number;
            demandaOciosa: number;
          }
        >;
      }
    >();

    for (let i = 0; i < preFiltered.length; i++) {
      const b = preFiltered[i];
      if (b.keyNum < minWindowKeyNum || b.keyNum > maxKeyNum) continue;

      let entry = ucMap.get(b.uc);
      if (!entry) {
        entry = {
          uc: b.uc,
          gerencia: b.gerencia,
          cidade: b.cidade,
          concessionaria: b.concessionaria,
          byMonth: new Map(),
        };
        ucMap.set(b.uc, entry);
      }

      const monthAgg = entry.byMonth.get(b.keyNum) || {
        ultrapPonta: 0,
        ultrapFPonta: 0,
        ultrapassagem: 0,
        reativoPonta: 0,
        reativoFPonta: 0,
        reativo: 0,
        ociosaPonta: 0,
        ociosaFPonta: 0,
        demandaOciosa: 0,
      };
      monthAgg.ultrapPonta += b.ultrapPonta;
      monthAgg.ultrapFPonta += b.ultrapFPonta;
      monthAgg.ultrapassagem += b.ultrapassagem;
      monthAgg.reativoPonta += b.reativoPonta;
      monthAgg.reativoFPonta += b.reativoFPonta;
      monthAgg.reativo += b.reativo;
      monthAgg.ociosaPonta += b.ociosaPonta;
      monthAgg.ociosaFPonta += b.ociosaFPonta;
      monthAgg.demandaOciosa += b.demandaOciosa;
      entry.byMonth.set(b.keyNum, monthAgg);
    }

    const records: UcAlarmRecord[] = [];

    ucMap.forEach((entry) => {
      let totalUltrap = 0;
      let totalUltrapPonta = 0;
      let totalUltrapFPonta = 0;
      let countUltrap = 0;

      let totalReativo = 0;
      let totalReativoPonta = 0;
      let totalReativoFPonta = 0;
      let countReativo = 0;

      let totalOciosa = 0;
      let totalOciosaPonta = 0;
      let totalOciosaFPonta = 0;
      let countOciosa = 0;

      let mesesComPerda = 0;

      const monthlySeries: MonthlyLossEntry[] = twelveMonthsSlots.map((slot) => {
        const mData = entry.byMonth.get(slot.keyNum);
        const uP = mData ? mData.ultrapPonta : 0;
        const uFP = mData ? mData.ultrapFPonta : 0;
        const u = mData ? mData.ultrapassagem : 0;

        const rP = mData ? mData.reativoPonta : 0;
        const rFP = mData ? mData.reativoFPonta : 0;
        const r = mData ? mData.reativo : 0;

        const dP = mData ? mData.ociosaPonta : 0;
        const dFP = mData ? mData.ociosaFPonta : 0;
        const d = mData ? mData.demandaOciosa : 0;

        const tot = u + r + d;

        if (u > 0) {
          totalUltrap += u;
          totalUltrapPonta += uP;
          totalUltrapFPonta += uFP;
          countUltrap += 1;
        }
        if (r > 0) {
          totalReativo += r;
          totalReativoPonta += rP;
          totalReativoFPonta += rFP;
          countReativo += 1;
        }
        if (d > 0) {
          totalOciosa += d;
          totalOciosaPonta += dP;
          totalOciosaFPonta += dFP;
          countOciosa += 1;
        }
        if (tot > 0) {
          mesesComPerda += 1;
        }

        return {
          keyNum: slot.keyNum,
          label: slot.label,
          demandaOciosa: d,
          demandaOciosaPonta: dP,
          demandaOciosaFPonta: dFP,
          reativoExcedente: r,
          reativoPonta: rP,
          reativoFPonta: rFP,
          ultrapassagem: u,
          ultrapPonta: uP,
          ultrapFPonta: uFP,
          total: tot,
        };
      });

      const allAlarms: IndividualAlarm[] = [];

      if (totalUltrap > 0) {
        const sev: SeverityLevel =
          countUltrap >= 3 || totalUltrap >= 5000
            ? "alta"
            : countUltrap >= 2 || totalUltrap >= 1000
              ? "media"
              : "baixa";
        allAlarms.push({
          tipo: "ultrapassagem",
          categoryKey: "ultrapassagem",
          severidade: sev,
          competenciasCount: countUltrap,
          totalCompetencias: totalWindowCompetencias,
          valor: totalUltrap,
          valorPonta: totalUltrapPonta,
          valorFPonta: totalUltrapFPonta,
          detalhe: `${countUltrap} de ${totalWindowCompetencias} competências com multa de ultrapassagem`,
        });
      }

      if (totalReativo > 0) {
        const sev: SeverityLevel =
          countReativo >= 3 || totalReativo >= 5000
            ? "alta"
            : countReativo >= 2 || totalReativo >= 1000
              ? "media"
              : "baixa";
        allAlarms.push({
          tipo: "fator de potencia",
          categoryKey: "reativoExcedente",
          severidade: sev,
          competenciasCount: countReativo,
          totalCompetencias: totalWindowCompetencias,
          valor: totalReativo,
          valorPonta: totalReativoPonta,
          valorFPonta: totalReativoFPonta,
          detalhe: `energia reativa excedente cobrada em ${countReativo} de ${totalWindowCompetencias} competências, com fator de potência abaixo de 0,92`,
        });
      }

      if (totalOciosa > 0) {
        const sev: SeverityLevel =
          countOciosa >= 4 || totalOciosa >= 8000
            ? "alta"
            : countOciosa >= 2 || totalOciosa >= 1500
              ? "media"
              : "baixa";
        allAlarms.push({
          tipo: "demanda ociosa",
          categoryKey: "demandaOciosa",
          severidade: sev,
          competenciasCount: countOciosa,
          totalCompetencias: totalWindowCompetencias,
          valor: totalOciosa,
          valorPonta: totalOciosaPonta,
          valorFPonta: totalOciosaFPonta,
          detalhe: `${countOciosa} de ${totalWindowCompetencias} competências com demanda contratada ociosa`,
        });
      }

      // Se um tipo de perda estiver selecionado isoladamente na tela principal, filtra os alarmes e recalcula os totais da UC para esse item
      const activeAlarms =
        selectedMainCategory === "all"
          ? allAlarms
          : allAlarms.filter((a) => a.categoryKey === selectedMainCategory);

      const valorEmRisco = activeAlarms.reduce((acc, a) => acc + a.valor, 0);
      if (valorEmRisco <= 0) return;

      const activeMesesComPerda =
        selectedMainCategory === "all"
          ? mesesComPerda
          : activeAlarms[0]?.competenciasCount || 0;

      const hasAlta =
        activeAlarms.some((a) => a.severidade === "alta") || valorEmRisco >= 10000;
      const hasMedia =
        activeAlarms.some((a) => a.severidade === "media") || valorEmRisco >= 1500;
      const severidade: SeverityLevel = hasAlta
        ? "alta"
        : hasMedia
          ? "media"
          : "baixa";

      records.push({
        uc: entry.uc,
        gerencia: entry.gerencia,
        cidade: entry.cidade,
        concessionaria: entry.concessionaria,
        severidade,
        alertasCount: activeAlarms.length,
        tiposStr: activeAlarms.map((a) => a.tipo).join(", "),
        valorEmRisco,
        detalheStr: activeAlarms.map((a) => a.detalhe).join(" · "),
        alarms: allAlarms, // preserva todos os alarmes no registro para permitir alternar itens isolados dentro do modal
        monthlySeries,
        mesesComPerda: activeMesesComPerda,
        totalCompetencias: totalWindowCompetencias,
        recorrenciaPct: Math.round(
          (activeMesesComPerda / totalWindowCompetencias) * 100
        ),
        recomendacao: buildRecomendacaoForAlarms(
          activeAlarms,
          entry.cidade,
          valorEmRisco
        ),
      });
    });

    return records.sort((a, b) => b.valorEmRisco - a.valorEmRisco);
  }, [
    normalizedBills,
    selectedGerencia,
    selectedConcessionaria,
    selectedYear,
    selectedMonth,
    selectedMainCategory,
  ]);

  // Apply search UC and severity slice filter
  const filteredRecords = useMemo(() => {
    const term = searchUc.trim().toLowerCase();
    const digitsOnly = term.replace(/\D/g, "");

    return ucAlarmRecords.filter((r) => {
      if (selectedSeverityFilter !== "all" && r.severidade !== selectedSeverityFilter) {
        return false;
      }
      if (!term) return true;
      const ucDigits = r.uc.replace(/\D/g, "");
      return (
        r.uc.toLowerCase().includes(term) ||
        (digitsOnly.length > 0 && ucDigits.includes(digitsOnly)) ||
        r.cidade.toLowerCase().includes(term) ||
        r.gerencia.toLowerCase().includes(term) ||
        r.tiposStr.toLowerCase().includes(term)
      );
    });
  }, [ucAlarmRecords, searchUc, selectedSeverityFilter]);

  // Donut Chart Data (UCs por Severidade)
  const severityChartData = useMemo(() => {
    let alta = 0;
    let media = 0;
    let baixa = 0;

    for (let i = 0; i < filteredRecords.length; i++) {
      const s = filteredRecords[i].severidade;
      if (s === "alta") alta++;
      else if (s === "media") media++;
      else baixa++;
    }

    return [
      { name: "alta", key: "alta" as SeverityLevel, value: alta, color: SEVERITY_COLORS.alta },
      { name: "media", key: "media" as SeverityLevel, value: media, color: SEVERITY_COLORS.media },
      { name: "baixa", key: "baixa" as SeverityLevel, value: baixa, color: SEVERITY_COLORS.baixa },
    ];
  }, [filteredRecords]);

  // Top 10 UCs Horizontal Bar Chart Data
  const top10ChartData = useMemo(() => {
    return filteredRecords.slice(0, 10).map((r) => ({
      uc: r.uc,
      axisLabel: `${r.uc}||${r.gerencia} · ${r.cidade}`,
      valorEmRisco: Math.round(r.valorEmRisco * 100) / 100,
      cidade: r.cidade,
      gerencia: r.gerencia,
    }));
  }, [filteredRecords]);

  // Modal selected record & navigation
  const activeModalIndex = useMemo(() => {
    if (!activeModalUc) return -1;
    return filteredRecords.findIndex((r) => r.uc === activeModalUc);
  }, [activeModalUc, filteredRecords]);

  const activeModalRecord =
    activeModalIndex >= 0 ? filteredRecords[activeModalIndex] : null;

  // Derived data inside the modal based on modalIsolatedCategory ("all" | "demandaOciosa" | "reativoExcedente" | "ultrapassagem")
  const modalIsolatedStats = useMemo(() => {
    if (!activeModalRecord) return null;

    if (modalIsolatedCategory === "all") {
      const totalVal = activeModalRecord.alarms.reduce((acc, a) => acc + a.valor, 0);
      const meses = activeModalRecord.monthlySeries.filter((m) => m.total > 0).length;
      return {
        categoryLabel: "Todos os Itens",
        totalValor: totalVal,
        totalPonta: activeModalRecord.alarms.reduce((acc, a) => acc + a.valorPonta, 0),
        totalFPonta: activeModalRecord.alarms.reduce((acc, a) => acc + a.valorFPonta, 0),
        mesesComPerda: meses,
        totalCompetencias: activeModalRecord.totalCompetencias,
        recorrenciaPct: Math.round((meses / activeModalRecord.totalCompetencias) * 100),
        visibleAlarms: activeModalRecord.alarms,
        recomendacao: buildRecomendacaoForAlarms(
          activeModalRecord.alarms,
          activeModalRecord.cidade,
          totalVal
        ),
      };
    }

    const meta = LOSS_CATEGORY_META[modalIsolatedCategory];
    const matchingAlarms = activeModalRecord.alarms.filter(
      (a) => a.categoryKey === modalIsolatedCategory
    );
    const totalVal = matchingAlarms.reduce((acc, a) => acc + a.valor, 0);
    const totalPonta = matchingAlarms.reduce((acc, a) => acc + a.valorPonta, 0);
    const totalFPonta = matchingAlarms.reduce((acc, a) => acc + a.valorFPonta, 0);
    const meses = activeModalRecord.monthlySeries.filter(
      (m) => m[modalIsolatedCategory] > 0
    ).length;

    return {
      categoryLabel: meta.label,
      totalValor: totalVal,
      totalPonta,
      totalFPonta,
      mesesComPerda: meses,
      totalCompetencias: activeModalRecord.totalCompetencias,
      recorrenciaPct: Math.round((meses / activeModalRecord.totalCompetencias) * 100),
      visibleAlarms: matchingAlarms,
      recomendacao:
        matchingAlarms.length > 0
          ? buildRecomendacaoForAlarms(
              matchingAlarms,
              activeModalRecord.cidade,
              totalVal
            )
          : `Nenhuma perda registrada para ${meta.label} nos últimos 12 meses nesta unidade.`,
    };
  }, [activeModalRecord, modalIsolatedCategory]);

  const handleOpenModalForUc = (uc: string) => {
    setActiveModalUc(uc);
    setModalIsolatedCategory(selectedMainCategory);
  };

  const toggleModalCategory = (cat: Exclude<IsolatedLossCategory, "all">) => {
    setModalIsolatedCategory((prev) => (prev === cat ? "all" : cat));
  };

  const toggleMainCategory = (cat: Exclude<IsolatedLossCategory, "all">) => {
    setSelectedMainCategory((prev) => (prev === cat ? "all" : cat));
  };

  const renderSeverityBadge = (sev: SeverityLevel) => {
    if (sev === "alta") {
      return (
        <span className="inline-flex items-center justify-center px-2.5 py-0.5 rounded-md text-[10px] font-extrabold uppercase tracking-wider bg-red-50 text-red-600 border border-red-200">
          ALTA
        </span>
      );
    }
    if (sev === "media") {
      return (
        <span className="inline-flex items-center justify-center px-2.5 py-0.5 rounded-md text-[10px] font-extrabold uppercase tracking-wider bg-amber-50 text-amber-600 border border-amber-200">
          MÉDIA
        </span>
      );
    }
    return (
      <span className="inline-flex items-center justify-center px-2.5 py-0.5 rounded-md text-[10px] font-extrabold uppercase tracking-wider bg-slate-100 text-slate-600 border border-slate-200">
        BAIXA
      </span>
    );
  };

  return (
    <div className="py-6 space-y-6">
      {/* Top Dark Header Bar */}
      <div className="bg-[#0b1320] text-white rounded-xl px-6 py-4 flex flex-col gap-4 shadow-md">
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <div className="w-1 h-9 bg-[#f97316] rounded-full shrink-0" />
            <div>
              <h2 className="text-sm font-extrabold uppercase tracking-wider text-white">
                ALARMES
              </h2>
              <p className="text-xs text-slate-400 mt-0.5">
                Situações que geram perda financeira, detectadas na janela de 12 meses.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <input
              type="text"
              value={searchUc}
              onChange={(e) => setSearchUc(e.target.value)}
              placeholder="BUSCAR UC..."
              className="bg-[#1b2434] border border-slate-700/80 text-slate-100 placeholder:text-slate-400 text-xs font-semibold rounded-lg px-3.5 py-2 w-40 focus:outline-none focus:border-orange-500 transition-colors"
            />

            <select
              value={selectedGerencia}
              onChange={(e) => setSelectedGerencia(e.target.value)}
              className="bg-[#1b2434] border border-slate-700/80 text-slate-100 text-xs font-bold uppercase rounded-lg px-3.5 py-2 focus:outline-none focus:border-orange-500 cursor-pointer"
            >
              <option value="all">TODAS AS GERÊNCIAS</option>
              {filterOptions.gerencias.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>

            <select
              value={selectedYear}
              onChange={(e) => setSelectedYear(e.target.value)}
              className="bg-[#1b2434] border border-slate-700/80 text-slate-100 text-xs font-bold uppercase rounded-lg px-3.5 py-2 focus:outline-none focus:border-orange-500 cursor-pointer"
            >
              <option value="all">TODOS OS ANOS</option>
              {filterOptions.years.map((y) => (
                <option key={y} value={String(y)}>
                  {y}
                </option>
              ))}
            </select>

            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
              className="bg-[#1b2434] border border-slate-700/80 text-slate-100 text-xs font-bold uppercase rounded-lg px-3.5 py-2 focus:outline-none focus:border-orange-500 cursor-pointer"
            >
              <option value="all">TODOS OS MESES</option>
              {MONTH_OPTIONS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>

            <select
              value={selectedConcessionaria}
              onChange={(e) => setSelectedConcessionaria(e.target.value)}
              className="bg-[#1b2434] border border-slate-700/80 text-slate-100 text-xs font-bold uppercase rounded-lg px-3.5 py-2 focus:outline-none focus:border-orange-500 cursor-pointer"
            >
              <option value="all">TODAS AS CONCESSIONÁRIAS</option>
              {filterOptions.concessionarias.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* Barra de Seleção Isolada por Tipo de Perda na Tela Principal */}
        <div className="pt-3 border-t border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-[11px] font-bold uppercase tracking-wider text-slate-400 mr-1">
              Selecionar item isolado:
            </span>

            <button
              type="button"
              onClick={() => setSelectedMainCategory("all")}
              className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all border ${
                selectedMainCategory === "all"
                  ? "bg-white text-slate-900 border-white shadow-xs"
                  : "bg-[#1b2434] text-slate-300 border-slate-700 hover:border-slate-500"
              }`}
            >
              Todos os Itens
            </button>

            {(
              ["demandaOciosa", "reativoExcedente", "ultrapassagem"] as Array<
                Exclude<IsolatedLossCategory, "all">
              >
            ).map((catKey) => {
              const meta = LOSS_CATEGORY_META[catKey];
              const isSelected = selectedMainCategory === catKey;
              return (
                <button
                  key={catKey}
                  type="button"
                  onClick={() => toggleMainCategory(catKey)}
                  className={`flex items-center gap-2 px-3 py-1.5 rounded-lg text-xs font-bold transition-all border ${
                    isSelected
                      ? "bg-white text-slate-900 border-white shadow-xs ring-2 ring-orange-500/40"
                      : "bg-[#1b2434] text-slate-300 border-slate-700 hover:border-slate-500"
                  }`}
                >
                  <span
                    className="w-3.5 h-2.5 rounded-[2px] inline-block shrink-0"
                    style={{ backgroundColor: meta.color }}
                  />
                  <span>{meta.label}</span>
                </button>
              );
            })}
          </div>

          {selectedMainCategory !== "all" && (
            <button
              type="button"
              onClick={() => setSelectedMainCategory("all")}
              className="flex items-center gap-1.5 text-xs font-bold text-orange-400 hover:text-orange-300 transition-colors"
            >
              <RotateCcw size={13} />
              <span>Mostrar todos os tipos acumulados</span>
            </button>
          )}
        </div>
      </div>

      {/* Middle 2-Column Charts Section */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Left Card: UCS POR SEVERIDADE */}
        <div className="bg-white rounded-xl border border-slate-200/80 p-6 shadow-xs flex flex-col justify-between">
          <div className="flex items-center justify-between mb-2">
            <div className="flex items-center gap-2">
              <h3 className="text-xs font-extrabold uppercase tracking-wider text-slate-900">
                UCS POR SEVERIDADE
              </h3>
              {selectedMainCategory !== "all" && (
                <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-slate-100 text-slate-700 border border-slate-200">
                  {LOSS_CATEGORY_META[selectedMainCategory].label}
                </span>
              )}
            </div>
            {selectedSeverityFilter !== "all" && (
              <button
                onClick={() => setSelectedSeverityFilter("all")}
                className="text-[11px] font-bold text-sanesul-primary hover:underline"
              >
                Limpar filtro ({selectedSeverityFilter.toUpperCase()})
              </button>
            )}
          </div>

          <div className="h-72 w-full flex flex-col items-center justify-center">
            {filteredRecords.length > 0 ? (
              <>
                <ResponsiveContainer width="100%" height={235}>
                  <PieChart>
                    <Pie
                      data={severityChartData}
                      cx="50%"
                      cy="50%"
                      innerRadius={68}
                      outerRadius={105}
                      paddingAngle={1.5}
                      dataKey="value"
                      stroke="#ffffff"
                      strokeWidth={2}
                      onClick={(entry) => {
                        if (entry && entry.key) {
                          setSelectedSeverityFilter((prev) =>
                            prev === entry.key ? "all" : entry.key
                          );
                        }
                      }}
                      className="cursor-pointer"
                    >
                      {severityChartData.map((entry) => (
                        <Cell key={entry.name} fill={entry.color} />
                      ))}
                    </Pie>
                    <Tooltip
                      formatter={(val: any, name: any) => [
                        `${val} UCs`,
                        `Severidade ${String(name).toUpperCase()}`,
                      ]}
                      contentStyle={{
                        borderRadius: "10px",
                        border: "1px solid #e2e8f0",
                        fontSize: "12px",
                        fontWeight: 600,
                      }}
                    />
                  </PieChart>
                </ResponsiveContainer>

                {/* Legend matching screenshot: alta, media, baixa */}
                <div className="flex items-center justify-center gap-5 mt-1">
                  {severityChartData.map((item) => (
                    <button
                      key={item.name}
                      onClick={() =>
                        setSelectedSeverityFilter((prev) =>
                          prev === item.key ? "all" : item.key
                        )
                      }
                      className={`flex items-center gap-1.5 text-xs transition-opacity ${
                        selectedSeverityFilter !== "all" &&
                        selectedSeverityFilter !== item.key
                          ? "opacity-40"
                          : "opacity-100"
                      }`}
                    >
                      <span
                        className="w-2.5 h-2.5 rounded-[2px] inline-block"
                        style={{ backgroundColor: item.color }}
                      />
                      <span className="text-slate-600 font-medium">
                        {item.name}
                      </span>
                    </button>
                  ))}
                </div>
              </>
            ) : (
              <div className="text-xs text-slate-400 italic">
                Nenhuma UC com alarme no filtro selecionado.
              </div>
            )}
          </div>
        </div>

        {/* Right Card: TOP 10 UCS POR VALOR EM RISCO */}
        <div className="bg-white rounded-xl border border-slate-200/80 p-6 shadow-xs flex flex-col">
          <div className="flex items-center justify-between mb-3">
            <h3 className="text-xs font-extrabold uppercase tracking-wider text-slate-900">
              TOP 10 UCS POR VALOR EM RISCO
            </h3>
            {selectedMainCategory !== "all" && (
              <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-slate-100 text-slate-700 border border-slate-200">
                Isolado: {LOSS_CATEGORY_META[selectedMainCategory].label}
              </span>
            )}
          </div>

          <div className="h-72 w-full">
            {top10ChartData.length > 0 ? (
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={top10ChartData}
                  layout="vertical"
                  margin={{ top: 4, right: 24, left: 10, bottom: 4 }}
                >
                  <CartesianGrid
                    strokeDasharray="3 3"
                    horizontal={false}
                    stroke="#f1f5f9"
                  />
                  <XAxis
                    type="number"
                    tickFormatter={(v) =>
                      Number(v).toLocaleString("pt-BR", {
                        maximumFractionDigits: 0,
                      })
                    }
                    tick={{ fontSize: 10, fill: "#64748b" }}
                    axisLine={{ stroke: "#e2e8f0" }}
                    tickLine={false}
                  />
                  <YAxis
                    type="category"
                    dataKey="axisLabel"
                    width={165}
                    tick={<Top10YAxisTick />}
                    axisLine={{ stroke: "#e2e8f0" }}
                    tickLine={false}
                    interval={0}
                  />
                  <Tooltip
                    formatter={(value: any) => [
                      `R$ ${formatBRL(Number(value))}`,
                      selectedMainCategory === "all"
                        ? "Valor em Risco"
                        : LOSS_CATEGORY_META[selectedMainCategory].label,
                    ]}
                    labelFormatter={(label: any) =>
                      String(label).replace("||", " — ")
                    }
                    contentStyle={{
                      borderRadius: "10px",
                      border: "1px solid #e2e8f0",
                      fontSize: "12px",
                      fontWeight: 600,
                    }}
                  />
                  <Bar
                    dataKey="valorEmRisco"
                    fill={
                      selectedMainCategory === "all"
                        ? "#004a99"
                        : LOSS_CATEGORY_META[selectedMainCategory].color
                    }
                    radius={[0, 3, 3, 0]}
                    barSize={15}
                    className="cursor-pointer"
                    onClick={(data: any) => {
                      if (data && data.uc) {
                        handleOpenModalForUc(data.uc);
                      }
                    }}
                  />
                </BarChart>
              </ResponsiveContainer>
            ) : (
              <div className="h-full flex items-center justify-center text-xs text-slate-400 italic">
                Nenhum dado para exibir no ranking.
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Bottom Table Card: ALERTAS POR UNIDADE CONSUMIDORA */}
      <div className="bg-white rounded-xl border border-slate-200/80 shadow-xs overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <h3 className="text-xs font-extrabold uppercase tracking-wider text-slate-900">
              ALERTAS POR UNIDADE CONSUMIDORA
            </h3>
            {selectedMainCategory !== "all" && (
              <span className="px-2.5 py-0.5 rounded-md text-[10px] font-bold bg-orange-50 text-orange-700 border border-orange-200">
                Filtrado por: {LOSS_CATEGORY_META[selectedMainCategory].label}
              </span>
            )}
          </div>
          <span className="text-xs font-medium text-slate-500">
            {filteredRecords.length}{" "}
            {filteredRecords.length === 1 ? "registro" : "registros"}
          </span>
        </div>

        <div className="overflow-x-auto max-h-[620px] overflow-y-auto">
          <table className="w-full text-left border-collapse">
            <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-slate-200/80">
              <tr>
                <th className="px-6 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                  UC
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                  GERÊNCIA
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                  CIDADE
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500 text-center">
                  SEVERIDADE
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500 text-center">
                  ALERTAS
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                  TIPOS
                </th>
                <th className="px-4 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500 text-right whitespace-nowrap">
                  VALOR EM RISCO (R$)
                </th>
                <th className="px-6 py-3 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                  DETALHE
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {filteredRecords.map((rec) => (
                <tr
                  key={rec.uc}
                  onClick={() => handleOpenModalForUc(rec.uc)}
                  className="hover:bg-slate-50/90 transition-colors cursor-pointer"
                >
                  <td className="px-6 py-3.5 font-mono text-slate-700 font-medium whitespace-nowrap">
                    {rec.uc}
                  </td>
                  <td className="px-4 py-3.5 text-slate-600 uppercase whitespace-nowrap">
                    {rec.gerencia}
                  </td>
                  <td className="px-4 py-3.5 text-slate-600 uppercase whitespace-nowrap">
                    {rec.cidade}
                  </td>
                  <td className="px-4 py-3.5 text-center whitespace-nowrap">
                    {renderSeverityBadge(rec.severidade)}
                  </td>
                  <td className="px-4 py-3.5 text-center font-semibold text-slate-700">
                    {rec.alertasCount}
                  </td>
                  <td className="px-4 py-3.5 text-slate-600 whitespace-nowrap">
                    {rec.tiposStr}
                  </td>
                  <td
                    className={`px-4 py-3.5 text-right font-bold whitespace-nowrap ${
                      rec.severidade === "alta"
                        ? "text-red-600"
                        : rec.severidade === "media"
                          ? "text-amber-600"
                          : "text-slate-700"
                    }`}
                  >
                    R$ {formatBRL(rec.valorEmRisco)}
                  </td>
                  <td className="px-6 py-3.5 text-slate-600 leading-relaxed max-w-xl">
                    {rec.detalheStr}
                  </td>
                </tr>
              ))}
              {filteredRecords.length === 0 && (
                <tr>
                  <td
                    colSpan={8}
                    className="px-6 py-12 text-center text-slate-400 italic"
                  >
                    Nenhuma situação de perda financeira detectada para os filtros informados.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Detail Modal when clicking any UC */}
      {activeModalRecord && modalIsolatedStats && (
        <div
          className="fixed inset-0 z-[80] bg-black/60 backdrop-blur-[2px] flex items-center justify-center p-4 overflow-y-auto"
          onClick={() => setActiveModalUc(null)}
        >
          <div
            className="bg-white rounded-2xl shadow-2xl w-full max-w-4xl overflow-hidden border border-slate-200 animate-in fade-in zoom-in-95 duration-150"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Dark Modal Header */}
            <div className="bg-[#0b1320] text-white px-6 py-4 flex items-center justify-between">
              <div>
                <p className="text-[11px] font-bold uppercase tracking-wider text-slate-400">
                  {activeModalRecord.gerencia} · {activeModalRecord.cidade}
                </p>
                <h3 className="text-xl font-extrabold text-white tracking-tight mt-0.5">
                  UC {activeModalRecord.uc}
                </h3>
              </div>
              <button
                onClick={() => setActiveModalUc(null)}
                className="w-8 h-8 rounded-lg flex items-center justify-center text-slate-400 hover:text-white hover:bg-slate-800 transition-colors"
                title="Fechar"
              >
                <X size={18} />
              </button>
            </div>

            {/* Modal Body */}
            <div className="p-6 space-y-6 max-h-[82vh] overflow-y-auto">
              {/* Alert & Recommendation Box (clicking any alarm row also isolates that item) */}
              <div className="bg-[#fff8f1] border border-[#fed7aa] rounded-xl p-5 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs font-extrabold uppercase tracking-wide text-[#c2410c]">
                    SEVERIDADE {activeModalRecord.severidade.toUpperCase()} · R${" "}
                    {formatBRL(modalIsolatedStats.totalValor)} EM RISCO
                    {modalIsolatedCategory !== "all" && (
                      <span className="ml-2 px-2 py-0.5 rounded bg-white/90 text-[#c2410c] border border-orange-300 text-[10px]">
                        ITEM ISOLADO: {modalIsolatedStats.categoryLabel.toUpperCase()}
                      </span>
                    )}
                  </div>
                  {modalIsolatedCategory !== "all" && (
                    <button
                      type="button"
                      onClick={() => setModalIsolatedCategory("all")}
                      className="text-[11px] font-bold text-[#c2410c] hover:underline flex items-center gap-1"
                    >
                      <RotateCcw size={12} />
                      <span>Ver todos os itens acumulados</span>
                    </button>
                  )}
                </div>

                <div className="space-y-2">
                  {activeModalRecord.alarms.map((al) => {
                    const isIsolated = modalIsolatedCategory === al.categoryKey;
                    const isDimmed =
                      modalIsolatedCategory !== "all" && !isIsolated;
                    return (
                      <button
                        key={al.tipo}
                        type="button"
                        onClick={() => toggleModalCategory(al.categoryKey)}
                        title="Clique para isolar este item e ver seus dados"
                        className={`w-full text-left flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg text-xs transition-all border ${
                          isIsolated
                            ? "bg-white border-orange-300 shadow-2xs ring-2 ring-orange-400/30"
                            : isDimmed
                              ? "opacity-45 border-transparent hover:opacity-80 hover:bg-white/50"
                              : "border-transparent hover:bg-white/70"
                        }`}
                      >
                        <div className="flex flex-wrap items-center gap-2 text-slate-700 leading-relaxed">
                          {renderSeverityBadge(al.severidade)}
                          <span>
                            {al.detalhe}{" "}
                            <strong className="font-bold text-slate-900">
                              (R$ {formatBRL(al.valor)})
                            </strong>
                          </span>
                        </div>
                        <span className="text-[10px] font-bold uppercase tracking-wider text-orange-700">
                          {isIsolated ? "Isolado ✓" : "Isolar item →"}
                        </span>
                      </button>
                    );
                  })}
                </div>

                <div className="border-t border-[#fed7aa] pt-3">
                  <p className="text-xs text-slate-700 leading-relaxed">
                    <span className="font-semibold text-slate-800">
                      Recomendação:
                    </span>{" "}
                    {modalIsolatedStats.recomendacao}
                  </p>
                </div>
              </div>

              {/* Monthly Losses Stacked / Isolated Bar Chart */}
              <div>
                <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
                  <h4 className="text-xs font-extrabold uppercase tracking-wider text-slate-600">
                    PERDAS POR MÊS, ÚLTIMOS 12 MESES (R$)
                    {modalIsolatedCategory !== "all" && (
                      <span className="ml-2 text-sanesul-primary">
                        — {modalIsolatedStats.categoryLabel.toUpperCase()}
                      </span>
                    )}
                  </h4>
                  <span className="text-[11px] text-slate-400">
                    Clique em um item abaixo para isolar seus dados mensais
                  </span>
                </div>

                {/* Interactive Legend Items (Demanda ociosa | Reativo excedente | Ultrapassagem) */}
                <div className="flex flex-wrap items-center justify-center gap-3 sm:gap-5 mb-4 text-xs">
                  {(
                    [
                      "demandaOciosa",
                      "reativoExcedente",
                      "ultrapassagem",
                    ] as Array<Exclude<IsolatedLossCategory, "all">>
                  ).map((catKey) => {
                    const meta = LOSS_CATEGORY_META[catKey];
                    const isIsolated = modalIsolatedCategory === catKey;
                    const isDimmed =
                      modalIsolatedCategory !== "all" && !isIsolated;
                    const itemTotal = activeModalRecord.monthlySeries.reduce(
                      (acc, m) => acc + m[catKey],
                      0
                    );

                    return (
                      <button
                        key={catKey}
                        type="button"
                        onClick={() => toggleModalCategory(catKey)}
                        className={`flex items-center gap-2.5 px-3.5 py-2 rounded-xl border transition-all cursor-pointer ${
                          isIsolated
                            ? "bg-slate-900 text-white border-slate-900 shadow-sm scale-[1.02]"
                            : isDimmed
                              ? "bg-slate-50 text-slate-400 border-slate-200 opacity-55 hover:opacity-90"
                              : "bg-white text-slate-700 border-slate-200 hover:border-slate-300 hover:bg-slate-50"
                        }`}
                      >
                        <span
                          className="w-7 h-3 rounded-[2px] inline-block shrink-0"
                          style={{ backgroundColor: meta.color }}
                        />
                        <span className="font-semibold">{meta.label}</span>
                        <span
                          className={`text-[11px] font-mono font-bold px-1.5 py-0.5 rounded ${
                            isIsolated
                              ? "bg-white/15 text-white"
                              : "bg-slate-100 text-slate-600"
                          }`}
                        >
                          R$ {formatBRL(itemTotal)}
                        </span>
                      </button>
                    );
                  })}

                  {modalIsolatedCategory !== "all" && (
                    <button
                      type="button"
                      onClick={() => setModalIsolatedCategory("all")}
                      className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs transition-colors"
                    >
                      <RotateCcw size={13} />
                      <span>Todos</span>
                    </button>
                  )}
                </div>

                <div className="h-60 w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart
                      data={activeModalRecord.monthlySeries}
                      margin={{ top: 8, right: 12, left: 8, bottom: 4 }}
                    >
                      <CartesianGrid
                        strokeDasharray="3 3"
                        stroke="#e2e8f0"
                      />
                      <XAxis
                        dataKey="label"
                        tick={{ fontSize: 11, fill: "#475569" }}
                        axisLine={{ stroke: "#cbd5e1" }}
                        tickLine={false}
                      />
                      <YAxis
                        tickFormatter={(v) =>
                          Number(v).toLocaleString("pt-BR", {
                            maximumFractionDigits: 0,
                          })
                        }
                        tick={{ fontSize: 11, fill: "#475569" }}
                        axisLine={{ stroke: "#cbd5e1" }}
                        tickLine={false}
                      />
                      <Tooltip
                        formatter={(value: any, name: any) => [
                          `R$ ${formatBRL(Number(value))}`,
                          name,
                        ]}
                        contentStyle={{
                          borderRadius: "10px",
                          border: "1px solid #e2e8f0",
                          fontSize: "12px",
                          fontWeight: 600,
                        }}
                      />
                      {(modalIsolatedCategory === "all" ||
                        modalIsolatedCategory === "demandaOciosa") && (
                        <Bar
                          dataKey="demandaOciosa"
                          name="Demanda ociosa"
                          stackId="loss"
                          fill="#f59e0b"
                          radius={
                            modalIsolatedCategory === "demandaOciosa"
                              ? [4, 4, 0, 0]
                              : undefined
                          }
                        />
                      )}
                      {(modalIsolatedCategory === "all" ||
                        modalIsolatedCategory === "reativoExcedente") && (
                        <Bar
                          dataKey="reativoExcedente"
                          name="Reativo excedente"
                          stackId="loss"
                          fill="#ef4444"
                          radius={
                            modalIsolatedCategory === "reativoExcedente"
                              ? [4, 4, 0, 0]
                              : undefined
                          }
                        />
                      )}
                      {(modalIsolatedCategory === "all" ||
                        modalIsolatedCategory === "ultrapassagem") && (
                        <Bar
                          dataKey="ultrapassagem"
                          name="Ultrapassagem"
                          stackId="loss"
                          fill="#7c3aed"
                          radius={
                            modalIsolatedCategory === "ultrapassagem"
                              ? [4, 4, 0, 0]
                              : undefined
                          }
                        />
                      )}
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Bottom KPI Cards (dynamically updated for the isolated item or all items) */}
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div className="bg-[#f8fafc] border border-slate-100 rounded-xl p-4 text-center">
                  <span className="block text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1">
                    TOTAL NO PERÍODO{" "}
                    {modalIsolatedCategory !== "all"
                      ? `(${modalIsolatedStats.categoryLabel.toUpperCase()})`
                      : ""}
                  </span>
                  <span className="text-lg font-extrabold text-slate-900">
                    R$ {formatBRL(modalIsolatedStats.totalValor)}
                  </span>
                  {modalIsolatedCategory !== "all" && (
                    <span className="block text-[11px] text-slate-500 mt-1">
                      Ponta: R$ {formatBRL(modalIsolatedStats.totalPonta)} · F.
                      Ponta: R$ {formatBRL(modalIsolatedStats.totalFPonta)}
                    </span>
                  )}
                </div>

                <div className="bg-[#f8fafc] border border-slate-100 rounded-xl p-4 text-center">
                  <span className="block text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1">
                    MESES COM PERDA
                  </span>
                  <span className="text-lg font-extrabold text-slate-900">
                    {modalIsolatedStats.mesesComPerda} de{" "}
                    {modalIsolatedStats.totalCompetencias}
                  </span>
                </div>

                <div className="bg-[#f8fafc] border border-slate-100 rounded-xl p-4 text-center">
                  <span className="block text-[10px] font-extrabold uppercase tracking-wider text-slate-400 mb-1">
                    RECORRÊNCIA
                  </span>
                  <span className="text-lg font-extrabold text-slate-900">
                    {modalIsolatedStats.recorrenciaPct}%
                  </span>
                </div>
              </div>

              {/* Detailed Monthly Data Table for the Selected / Isolated Item */}
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="bg-slate-50 px-4 py-2.5 border-b border-slate-200 flex items-center justify-between">
                  <span className="text-[11px] font-extrabold uppercase tracking-wider text-slate-700">
                    DADOS MENSAIS DETALHADOS —{" "}
                    {modalIsolatedCategory === "all"
                      ? "TODOS OS ITENS (12 COMPETÊNCIAS)"
                      : `${modalIsolatedStats.categoryLabel.toUpperCase()} (PONTA E FORA PONTA)`}
                  </span>
                  <span className="text-[11px] font-semibold text-slate-500">
                    Total: R$ {formatBRL(modalIsolatedStats.totalValor)}
                  </span>
                </div>

                <div className="overflow-x-auto max-h-64 overflow-y-auto">
                  {modalIsolatedCategory === "all" ? (
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="bg-white border-b border-slate-200 sticky top-0">
                        <tr>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-500">
                            COMPETÊNCIA
                          </th>
                          <th
                            onClick={() => setModalIsolatedCategory("demandaOciosa")}
                            className="px-4 py-2.5 text-[10px] font-bold uppercase text-amber-600 text-right cursor-pointer hover:underline"
                          >
                            DEMANDA OCIOSA (R$)
                          </th>
                          <th
                            onClick={() => setModalIsolatedCategory("reativoExcedente")}
                            className="px-4 py-2.5 text-[10px] font-bold uppercase text-red-600 text-right cursor-pointer hover:underline"
                          >
                            REATIVO EXCEDENTE (R$)
                          </th>
                          <th
                            onClick={() => setModalIsolatedCategory("ultrapassagem")}
                            className="px-4 py-2.5 text-[10px] font-bold uppercase text-purple-700 text-right cursor-pointer hover:underline"
                          >
                            ULTRAPASSAGEM (R$)
                          </th>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-700 text-right">
                            TOTAL MÊS (R$)
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {activeModalRecord.monthlySeries.map((m) => (
                          <tr
                            key={m.keyNum}
                            className={
                              m.total > 0
                                ? "bg-white hover:bg-slate-50"
                                : "bg-slate-50/40 text-slate-400"
                            }
                          >
                            <td className="px-4 py-2 font-mono font-semibold">
                              {m.label}
                            </td>
                            <td className="px-4 py-2 text-right font-mono">
                              R$ {formatBRL(m.demandaOciosa)}
                            </td>
                            <td className="px-4 py-2 text-right font-mono">
                              R$ {formatBRL(m.reativoExcedente)}
                            </td>
                            <td className="px-4 py-2 text-right font-mono">
                              R$ {formatBRL(m.ultrapassagem)}
                            </td>
                            <td className="px-4 py-2 text-right font-mono font-bold text-slate-800">
                              R$ {formatBRL(m.total)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="bg-white border-b border-slate-200 sticky top-0">
                        <tr>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-500">
                            COMPETÊNCIA
                          </th>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-500 text-right">
                            PONTA (R$)
                          </th>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-500 text-right">
                            FORA PONTA (R$)
                          </th>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-700 text-right">
                            TOTAL {modalIsolatedStats.categoryLabel.toUpperCase()} (R$)
                          </th>
                          <th className="px-4 py-2.5 text-[10px] font-bold uppercase text-slate-500 text-right">
                            % DO ITEM NO PERÍODO
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {activeModalRecord.monthlySeries.map((m) => {
                          const valPonta =
                            modalIsolatedCategory === "demandaOciosa"
                              ? m.demandaOciosaPonta
                              : modalIsolatedCategory === "reativoExcedente"
                                ? m.reativoPonta
                                : m.ultrapPonta;
                          const valFPonta =
                            modalIsolatedCategory === "demandaOciosa"
                              ? m.demandaOciosaFPonta
                              : modalIsolatedCategory === "reativoExcedente"
                                ? m.reativoFPonta
                                : m.ultrapFPonta;
                          const valTotal = m[modalIsolatedCategory];
                          const pct =
                            modalIsolatedStats.totalValor > 0
                              ? (valTotal / modalIsolatedStats.totalValor) * 100
                              : 0;

                          return (
                            <tr
                              key={m.keyNum}
                              className={
                                valTotal > 0
                                  ? "bg-white hover:bg-slate-50"
                                  : "bg-slate-50/40 text-slate-400"
                              }
                            >
                              <td className="px-4 py-2 font-mono font-semibold">
                                {m.label}
                              </td>
                              <td className="px-4 py-2 text-right font-mono">
                                R$ {formatBRL(valPonta)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono">
                                R$ {formatBRL(valFPonta)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono font-bold text-slate-900">
                                R$ {formatBRL(valTotal)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono text-slate-600">
                                {pct.toFixed(1).replace(".", ",")}%
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  )}
                </div>
              </div>
            </div>

            {/* Modal Footer with Anterior / Counter / Próxima */}
            <div className="px-6 py-4 bg-white border-t border-slate-100 flex items-center justify-between">
              <button
                type="button"
                disabled={activeModalIndex <= 0}
                onClick={() => {
                  if (activeModalIndex > 0) {
                    setActiveModalUc(filteredRecords[activeModalIndex - 1].uc);
                  }
                }}
                className="px-4 py-2 rounded-lg text-xs font-bold text-white bg-[#004a99] hover:bg-[#003b7a] disabled:bg-slate-300 disabled:cursor-not-allowed transition-colors"
              >
                ← Anterior
              </button>

              <span className="text-xs font-medium text-slate-500">
                {activeModalIndex + 1} de {filteredRecords.length}
              </span>

              <button
                type="button"
                disabled={
                  activeModalIndex < 0 ||
                  activeModalIndex >= filteredRecords.length - 1
                }
                onClick={() => {
                  if (activeModalIndex < filteredRecords.length - 1) {
                    setActiveModalUc(filteredRecords[activeModalIndex + 1].uc);
                  }
                }}
                className="px-4 py-2 rounded-lg text-xs font-bold text-white bg-[#004a99] hover:bg-[#003b7a] disabled:bg-slate-300 disabled:cursor-not-allowed transition-colors"
              >
                Próxima →
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
