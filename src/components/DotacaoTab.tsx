import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import {
  ResponsiveContainer,
  ComposedChart,
  Bar,
  Line,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
} from "recharts";
import {
  Download,
  ExternalLink,
  RefreshCw,
  AlertTriangle,
  Info,
  FileSpreadsheet,
  SlidersHorizontal,
  Building2,
  CheckCircle2,
  HelpCircle,
} from "lucide-react";

export interface DotacaoBillInput {
  id: string;
  uc: string;
  anoLeitura: string;
  mesReferencia: string;
  valorTotal: string;
  consumoKwh?: string;
  consumoGrupoB?: string;
  consumoKwhGrupoB?: string;
  consumoKwhPonta?: string;
  consumoKwhIntermediaria?: string;
  consumoKwhForaPonta?: string;
  concessionaria?: string;
  cidade?: string;
  gerencia?: string;
  mercado?: string;
  subgrupo?: string;
  tipo?: string;
  pis?: string;
  cofins?: string;
  icms?: string;
  cip?: string;
}

interface DotacaoTabProps {
  bills: DotacaoBillInput[];
  getGerencia: (uc: string) => string;
  getCidade: (uc: string, fallback?: string) => string;
  formatMonth: (month: string | number) => string;
  getMonthNumber: (month: string | number) => number;
  parseValue: (val: string | number) => number;
  freeMarketUcs: Set<string>;
  onGoToFaturas: () => void;
  showAlert: (title: string, message: string) => void;
}

type TariffFlagKey = "verde" | "amarela" | "vermelha1" | "vermelha2";
type ScenarioKey = "otimista" | "base" | "conservador";

interface TariffFlagConfig {
  label: string;
  shortLabel: string;
  addPerKwh: number; // R$/kWh oficial ANEEL (sem tributos)
  textColor: string;
}

const TARIFF_FLAGS: Record<TariffFlagKey, TariffFlagConfig> = {
  verde: {
    label: "Verde",
    shortLabel: "Verde",
    addPerKwh: 0,
    textColor: "text-emerald-700",
  },
  amarela: {
    label: "Amarela (+R$ 0,01885/kWh)",
    shortLabel: "Amarela",
    addPerKwh: 0.01885,
    textColor: "text-amber-700",
  },
  vermelha1: {
    label: "Vermelha P1 (+R$ 0,04463/kWh)",
    shortLabel: "Vermelha P1",
    addPerKwh: 0.04463,
    textColor: "text-orange-700",
  },
  vermelha2: {
    label: "Vermelha P2 (+R$ 0,07877/kWh)",
    shortLabel: "Vermelha P2",
    addPerKwh: 0.07877,
    textColor: "text-rose-700",
  },
};

const MONTH_NAMES = [
  "Janeiro",
  "Fevereiro",
  "Março",
  "Abril",
  "Maio",
  "Junho",
  "Julho",
  "Agosto",
  "Setembro",
  "Outubro",
  "Novembro",
  "Dezembro",
];

const MONTH_SHORT = [
  "Jan",
  "Fev",
  "Mar",
  "Abr",
  "Mai",
  "Jun",
  "Jul",
  "Ago",
  "Set",
  "Out",
  "Nov",
  "Dez",
];

// Municípios de Mato Grosso do Sul atendidos pela Neoenergia Elektro
const ELEKTRO_MS_CITIES = [
  "TRES LAGOAS",
  "TRÊS LAGOAS",
  "SELVIRIA",
  "SELVÍRIA",
  "BRASILANDIA",
  "BRASILÂNDIA",
  "ANAURILANDIA",
  "ANAURILÂNDIA",
  "SANTA RITA DO PARDO",
];

// Dados regulatórios verificados (ANEEL e calculadoraenergia.com.br)
const OFFICIAL_REFERENCE = {
  energisa: {
    tarifaSemImpostosKwh: 0.9866, // calculadoraenergia.com.br/tarifa/energisa-ms (vigência 24/04/2026)
    tusdKwh: 0.662,
    teKwh: 0.325,
    icmsMsRate: 0.17, // ICMS 17% por dentro em MS
    tarifaComIcmsKwh: 0.9866 / (1 - 0.17), // ~R$ 1,1887/kWh
    reajuste2026Medio: 12.11, // REH ANEEL 3.582/2026 (vigência 24/04/2026)
    reajuste2026BT: 11.98,
    reajuste2026AT: 12.39,
    reajuste2025Medio: 1.33, // REH ANEEL 3.441/2025 (vigência 08/04/2025)
    rtp2023Medio: 9.28, // RTP Abr/2023 (ciclo 2023-2028)
    dataBaseMes: 4, // Abril
    diferimento2026Milhoes: 21,
  },
  elektro: {
    tarifaSemImpostosKwh: 0.892, // calculadoraenergia.com.br/tarifa/elektro (B1/B3 convencional)
    tusdKwh: 0.565,
    teKwh: 0.326,
    icmsMsRate: 0.17,
    tarifaComIcmsKwh: 0.892 / (1 - 0.17), // ~R$ 1,0747/kWh
    reajuste2026Medio: 9.58, // RTA ANEEL 2026 (vigência 27/08/2026)
    reajuste2026BT: 12.19,
    reajuste2026AT: 4.1,
    reajuste2025Medio: 11.88, // REH ANEEL 3.510/2025 (vigência 27/08/2025)
    rtp2023Medio: -8.32, // RTP Ago/2023 (ciclo 4 anos: 2023-2027)
    dataBaseMes: 8, // 27 de Agosto -> efeito pleno mensal a partir de Setembro
  },
  macro: {
    ipcaFocus2027: 5.32, // Boletim Focus Dez/2026
    ipcaCopom2027: 5.1, // Ata Copom Dez/2026
  },
};

const SCENARIO_PRESETS: Record<
  ScenarioKey,
  {
    label: string;
    description: string;
    energisa2027Pct: number;
    elektro2027Pct: number;
    growthPct: number;
    flags: TariffFlagKey[];
  }
> = {
  otimista: {
    label: "Otimista",
    description: "IPCA próximo à projeção Copom (~5,1%) e hidrologia favorável",
    energisa2027Pct: 5.8,
    elektro2027Pct: 5.0,
    growthPct: 0,
    flags: [
      "verde",
      "verde",
      "verde",
      "verde",
      "verde",
      "amarela",
      "amarela",
      "amarela",
      "amarela",
      "verde",
      "verde",
      "verde",
    ],
  },
  base: {
    label: "Base (Recomendado)",
    description:
      "IPCA Focus 2027 (5,32%) + encargos CDE/diferimento (Energisa) e RTP quadrienal (Elektro)",
    energisa2027Pct: 7.5,
    elektro2027Pct: 6.8,
    growthPct: 0,
    flags: [
      "verde",
      "verde",
      "verde",
      "verde",
      "amarela",
      "amarela",
      "amarela",
      "vermelha1",
      "vermelha1",
      "vermelha1",
      "verde",
      "verde",
    ],
  },
  conservador: {
    label: "Conservador",
    description:
      "Margem orçamentária prudencial para pressão de CDE, RTP Elektro e seca severa",
    energisa2027Pct: 9.8,
    elektro2027Pct: 9.0,
    growthPct: 2.0,
    flags: [
      "verde",
      "verde",
      "verde",
      "amarela",
      "amarela",
      "vermelha1",
      "vermelha1",
      "vermelha2",
      "vermelha2",
      "vermelha1",
      "amarela",
      "verde",
    ],
  },
};

const formatBRL = (val: number) =>
  val.toLocaleString("pt-BR", {
    style: "currency",
    currency: "BRL",
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

const formatNum = (val: number, decimals = 0) =>
  val.toLocaleString("pt-BR", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });

export const DotacaoTab: React.FC<DotacaoTabProps> = ({
  bills,
  getGerencia,
  getCidade,
  formatMonth,
  getMonthNumber,
  parseValue,
  freeMarketUcs,
  onGoToFaturas,
  showAlert,
}) => {
  const [scenario, setScenario] = useState<ScenarioKey>("base");
  const [energisa2027Pct, setEnergisa2027Pct] = useState<number>(
    SCENARIO_PRESETS.base.energisa2027Pct
  );
  const [elektro2027Pct, setElektro2027Pct] = useState<number>(
    SCENARIO_PRESETS.base.elektro2027Pct
  );
  const [consumptionGrowthPct, setConsumptionGrowthPct] = useState<number>(
    SCENARIO_PRESETS.base.growthPct
  );
  const [apply2026CarryOver, setApply2026CarryOver] = useState<boolean>(true);
  const [includeFlags, setIncludeFlags] = useState<boolean>(true);
  const [monthlyFlags, setMonthlyFlags] = useState<TariffFlagKey[]>(
    SCENARIO_PRESETS.base.flags
  );
  const [selectedGerencia, setSelectedGerencia] = useState<string>("all");

  const applyPreset = (key: ScenarioKey) => {
    const preset = SCENARIO_PRESETS[key];
    setScenario(key);
    setEnergisa2027Pct(preset.energisa2027Pct);
    setElektro2027Pct(preset.elektro2027Pct);
    setConsumptionGrowthPct(preset.growthPct);
    setMonthlyFlags([...preset.flags]);
  };

  const availableGerencias = useMemo(() => {
    const set = new Set<string>();
    bills.forEach((b) => {
      const g = (b.gerencia || getGerencia(String(b.uc || "")) || "").trim();
      if (g) set.add(g);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [bills, getGerencia]);

  // Processamento dos dados históricos das faturas e projeção 2027
  const projection = useMemo(() => {
    const filteredBills =
      selectedGerencia === "all"
        ? bills
        : bills.filter((b) => {
            const g = (b.gerencia || getGerencia(String(b.uc || "")) || "").trim();
            return g === selectedGerencia;
          });

    let totalBillsUsed = 0;
    let inferredUtilityCount = 0;
    let estimatedConsumptionCount = 0;
    let zeroCostBillsSkipped = 0;
    let totalFreeMarketBills = 0;
    let totalCaptiveBills = 0;
    let energisaBillCount = 0;
    let elektroBillCount = 0;

    // Estrutura por (mês 1..12) -> por ano -> agregados separados Energisa vs Elektro
    type YearBucket = {
      year: number;
      energisaCost: number;
      energisaKwh: number;
      energisaCaptiveKwh: number;
      elektroCost: number;
      elektroKwh: number;
      elektroCaptiveKwh: number;
      billCount: number;
      taxSum: number;
      costForTaxSum: number;
    };

    const byMonthAndYear: Record<number, Record<number, YearBucket>> = {};
    for (let m = 1; m <= 12; m++) {
      byMonthAndYear[m] = {};
    }

    const yearsFoundSet = new Set<number>();

    filteredBills.forEach((b) => {
      const mNum = getMonthNumber(formatMonth(b.mesReferencia));
      const yr = parseInt(String(b.anoLeitura || "0"), 10);
      if (mNum < 1 || mNum > 12 || !yr || yr < 2018 || yr > 2026) return;

      const cost = parseValue(b.valorTotal);
      if (cost <= 0) {
        zeroCostBillsSkipped += 1;
        return;
      }

      const uc = String(b.uc || "").trim();
      const rawConc = String(b.concessionaria || "").toUpperCase().trim();
      let utility: "ENERGISA" | "ELEKTRO" = "ENERGISA";

      if (rawConc.includes("ELEKTRO")) {
        utility = "ELEKTRO";
      } else if (rawConc.includes("ENERGISA")) {
        utility = "ENERGISA";
      } else {
        // Inferência por município quando concessionária está ausente na fatura
        const cityNorm = String(getCidade(uc, b.cidade) || "")
          .toUpperCase()
          .trim();
        const isElektroCity = ELEKTRO_MS_CITIES.some((c) => cityNorm.includes(c));
        utility = isElektroCity ? "ELEKTRO" : "ENERGISA";
        inferredUtilityCount += 1;
      }

      if (utility === "ELEKTRO") elektroBillCount += 1;
      else energisaBillCount += 1;

      // Consumo real registrado na fatura
      let kwh =
        parseValue(b.consumoKwhPonta || 0) +
        parseValue(b.consumoKwhForaPonta || 0) +
        parseValue(b.consumoKwhIntermediaria || 0) +
        parseValue(b.consumoKwhGrupoB || b.consumoGrupoB || 0);

      if (kwh <= 0) {
        kwh = parseValue(b.consumoKwh || 0);
      }

      // Se o consumo não constar na fatura, estima-se com base na tarifa de referência (calculadoraenergia.com.br)
      if (kwh <= 0) {
        const refTariff =
          utility === "ELEKTRO"
            ? OFFICIAL_REFERENCE.elektro.tarifaComIcmsKwh
            : OFFICIAL_REFERENCE.energisa.tarifaComIcmsKwh;
        kwh = cost / refTariff;
        estimatedConsumptionCount += 1;
      }

      const isFree =
        String(b.mercado || "").toUpperCase().includes("LIVRE") ||
        freeMarketUcs.has(uc);
      if (isFree) totalFreeMarketBills += 1;
      else totalCaptiveBills += 1;

      const taxes =
        parseValue(b.icms || 0) +
        parseValue(b.pis || 0) +
        parseValue(b.cofins || 0);

      if (!byMonthAndYear[mNum][yr]) {
        byMonthAndYear[mNum][yr] = {
          year: yr,
          energisaCost: 0,
          energisaKwh: 0,
          energisaCaptiveKwh: 0,
          elektroCost: 0,
          elektroKwh: 0,
          elektroCaptiveKwh: 0,
          billCount: 0,
          taxSum: 0,
          costForTaxSum: 0,
        };
      }

      const bucket = byMonthAndYear[mNum][yr];
      if (utility === "ELEKTRO") {
        bucket.elektroCost += cost;
        bucket.elektroKwh += kwh;
        if (!isFree) bucket.elektroCaptiveKwh += kwh;
      } else {
        bucket.energisaCost += cost;
        bucket.energisaKwh += kwh;
        if (!isFree) bucket.energisaCaptiveKwh += kwh;
      }
      bucket.billCount += 1;
      if (taxes > 0 && taxes < cost) {
        bucket.taxSum += taxes;
        bucket.costForTaxSum += cost;
      }

      yearsFoundSet.add(yr);
      totalBillsUsed += 1;
    });

    // Para cada mês (1..12), seleciona o ano mais recente com dados (preferencialmente 2026)
    const rawMonthlyBase: Array<{
      month: number;
      baseYear: number | null;
      isMissingHistory: boolean;
      energisaCost: number;
      energisaKwh: number;
      energisaCaptiveKwh: number;
      elektroCost: number;
      elektroKwh: number;
      elektroCaptiveKwh: number;
      billCount: number;
      effectiveTaxRate: number;
    }> = [];

    let observedTaxSum = 0;
    let observedCostForTax = 0;

    for (let m = 1; m <= 12; m++) {
      const years = Object.keys(byMonthAndYear[m])
        .map(Number)
        .sort((a, b) => b - a);
      if (years.length > 0) {
        const latestYear = years[0];
        const b = byMonthAndYear[m][latestYear];
        observedTaxSum += b.taxSum;
        observedCostForTax += b.costForTaxSum;
        rawMonthlyBase.push({
          month: m,
          baseYear: latestYear,
          isMissingHistory: false,
          energisaCost: b.energisaCost,
          energisaKwh: b.energisaKwh,
          energisaCaptiveKwh: b.energisaCaptiveKwh,
          elektroCost: b.elektroCost,
          elektroKwh: b.elektroKwh,
          elektroCaptiveKwh: b.elektroCaptiveKwh,
          billCount: b.billCount,
          effectiveTaxRate:
            b.costForTaxSum > 0 ? b.taxSum / b.costForTaxSum : 0.215,
        });
      } else {
        rawMonthlyBase.push({
          month: m,
          baseYear: null,
          isMissingHistory: true,
          energisaCost: 0,
          energisaKwh: 0,
          energisaCaptiveKwh: 0,
          elektroCost: 0,
          elektroKwh: 0,
          elektroCaptiveKwh: 0,
          billCount: 0,
          effectiveTaxRate: 0.215,
        });
      }
    }

    const availableMonthsBase = rawMonthlyBase.filter((r) => !r.isMissingHistory);
    const missingMonthsList = rawMonthlyBase
      .filter((r) => r.isMissingHistory)
      .map((r) => MONTH_NAMES[r.month - 1]);

    // Carga tributária efetiva média observada (ICMS 17% + PIS/COFINS ~4-5%), limitada entre 17% e 28%
    const avgTaxRate =
      observedCostForTax > 0
        ? Math.min(0.28, Math.max(0.17, observedTaxSum / observedCostForTax))
        : 0.215; // ICMS 17% + PIS/COFINS médio ~4,5%
    const flagTaxMultiplier = 1 / (1 - avgTaxRate);

    // Médias dos meses disponíveis para preencher eventuais meses sem faturas históricas
    const avgBase =
      availableMonthsBase.length > 0
        ? {
            energisaCost:
              availableMonthsBase.reduce((s, r) => s + r.energisaCost, 0) /
              availableMonthsBase.length,
            energisaKwh:
              availableMonthsBase.reduce((s, r) => s + r.energisaKwh, 0) /
              availableMonthsBase.length,
            energisaCaptiveKwh:
              availableMonthsBase.reduce((s, r) => s + r.energisaCaptiveKwh, 0) /
              availableMonthsBase.length,
            elektroCost:
              availableMonthsBase.reduce((s, r) => s + r.elektroCost, 0) /
              availableMonthsBase.length,
            elektroKwh:
              availableMonthsBase.reduce((s, r) => s + r.elektroKwh, 0) /
              availableMonthsBase.length,
            elektroCaptiveKwh:
              availableMonthsBase.reduce((s, r) => s + r.elektroCaptiveKwh, 0) /
              availableMonthsBase.length,
          }
        : {
            energisaCost: 0,
            energisaKwh: 0,
            energisaCaptiveKwh: 0,
            elektroCost: 0,
            elektroKwh: 0,
            elektroCaptiveKwh: 0,
          };

    const mostRecentYear =
      yearsFoundSet.size > 0 ? Math.max(...Array.from(yearsFoundSet)) : 2026;

    const growthFactor = 1 + consumptionGrowthPct / 100;
    const energisa2026Factor = 1 + OFFICIAL_REFERENCE.energisa.reajuste2026Medio / 100;
    const elektro2026Factor = 1 + OFFICIAL_REFERENCE.elektro.reajuste2026Medio / 100;
    const energisa2027Factor = 1 + energisa2027Pct / 100;
    const elektro2027Factor = 1 + elektro2027Pct / 100;

    // Calcula cada mês de 2027
    const rows = rawMonthlyBase.map((row, idx) => {
      const m = row.month; // 1..12
      const baseEnergisaCost = row.isMissingHistory
        ? avgBase.energisaCost
        : row.energisaCost;
      const baseEnergisaKwh = row.isMissingHistory
        ? avgBase.energisaKwh
        : row.energisaKwh;
      const baseEnergisaCaptiveKwh = row.isMissingHistory
        ? avgBase.energisaCaptiveKwh
        : row.energisaCaptiveKwh;

      const baseElektroCost = row.isMissingHistory
        ? avgBase.elektroCost
        : row.elektroCost;
      const baseElektroKwh = row.isMissingHistory
        ? avgBase.elektroKwh
        : row.elektroKwh;
      const baseElektroCaptiveKwh = row.isMissingHistory
        ? avgBase.elektroCaptiveKwh
        : row.elektroCaptiveKwh;

      const baseTotalCost = baseEnergisaCost + baseElektroCost;
      const baseTotalKwh = baseEnergisaKwh + baseElektroKwh;
      const effectiveBaseYear = row.baseYear ?? mostRecentYear;

      // Fator Energisa MS (data-base Abril: Abr/2026 oficial +12,11%; Abr/2027 estimado)
      let energisaMultiplier = 1;
      let energisaRuleLabel = "";
      if (m <= 3) {
        // Jan-Mar/2027: ainda sob tarifa de Abr/2026 (não aplica reajuste de Abr/2027)
        if (apply2026CarryOver && (effectiveBaseYear <= 2026)) {
          // Base Jan-Mar/2026 (ou <=2025) era anterior ao reajuste oficial de 24/04/2026
          energisaMultiplier = energisa2026Factor;
          energisaRuleLabel = `Carreg. Abr/26 (+${OFFICIAL_REFERENCE.energisa.reajuste2026Medio.toFixed(2).replace(".", ",")}%)`;
        } else {
          energisaMultiplier = 1;
          energisaRuleLabel = "Tarifa Abr/26 vigente";
        }
      } else {
        // Abr-Dez/2027: vigora reajuste estimado de Abr/2027
        if (apply2026CarryOver && effectiveBaseYear <= 2025) {
          energisaMultiplier = energisa2026Factor * energisa2027Factor;
          energisaRuleLabel = `2026 + Est. Abr/27 (+${((energisaMultiplier - 1) * 100).toFixed(1).replace(".", ",")}%)`;
        } else {
          energisaMultiplier = energisa2027Factor;
          energisaRuleLabel = `Est. Abr/27 (+${energisa2027Pct.toFixed(2).replace(".", ",")}%)`;
        }
      }

      // Fator Neoenergia Elektro (data-base 27 de Agosto: Ago/2026 oficial +9,58%; RTP Ago/2027 estimada -> efeito pleno Set-Dez/2027)
      let elektroMultiplier = 1;
      let elektroRuleLabel = "";
      if (m <= 8) {
        // Jan-Ago/2027: sob tarifa de 27/08/2026 (agosto tem 4 dias da RTP 2027, efeito mensal cheio em Setembro)
        if (apply2026CarryOver && effectiveBaseYear <= 2026) {
          elektroMultiplier = elektro2026Factor;
          elektroRuleLabel = `Carreg. Ago/26 (+${OFFICIAL_REFERENCE.elektro.reajuste2026Medio.toFixed(2).replace(".", ",")}%)`;
        } else {
          elektroMultiplier = 1;
          elektroRuleLabel = "Tarifa Ago/26 vigente";
        }
      } else {
        // Set-Dez/2027: vigora RTP estimada de Ago/2027
        if (apply2026CarryOver && effectiveBaseYear <= 2025) {
          elektroMultiplier = elektro2026Factor * elektro2027Factor;
          elektroRuleLabel = `2026 + RTP Est. (+${((elektroMultiplier - 1) * 100).toFixed(1).replace(".", ",")}%)`;
        } else {
          elektroMultiplier = elektro2027Factor;
          elektroRuleLabel = `RTP Est. Ago/27 (+${elektro2027Pct.toFixed(2).replace(".", ",")}%)`;
        }
      }

      const projEnergisaKwh = baseEnergisaKwh * growthFactor;
      const projElektroKwh = baseElektroKwh * growthFactor;
      const projTotalKwh = projEnergisaKwh + projElektroKwh;

      const projEnergisaNoFlag = baseEnergisaCost * growthFactor * energisaMultiplier;
      const projElektroNoFlag = baseElektroCost * growthFactor * elektroMultiplier;

      const flagKey = monthlyFlags[idx];
      const flagConf = TARIFF_FLAGS[flagKey];

      // Bandeira tarifária incide apenas sobre o consumo do Mercado Cativo (+ tributos por dentro)
      const projEnergisaCaptiveKwh = baseEnergisaCaptiveKwh * growthFactor;
      const projElektroCaptiveKwh = baseElektroCaptiveKwh * growthFactor;

      const flagImpactEnergisa = includeFlags
        ? projEnergisaCaptiveKwh * flagConf.addPerKwh * flagTaxMultiplier
        : 0;
      const flagImpactElektro = includeFlags
        ? projElektroCaptiveKwh * flagConf.addPerKwh * flagTaxMultiplier
        : 0;
      const flagImpactTotal = flagImpactEnergisa + flagImpactElektro;

      const projEnergisaTotal = projEnergisaNoFlag + flagImpactEnergisa;
      const projElektroTotal = projElektroNoFlag + flagImpactElektro;
      const projGrandTotal = projEnergisaTotal + projElektroTotal;

      const tariffAdjustmentImpact =
        projEnergisaNoFlag + projElektroNoFlag - baseTotalCost;
      const variationPct =
        baseTotalCost > 0
          ? ((projGrandTotal - baseTotalCost) / baseTotalCost) * 100
          : 0;

      const isProjectedWithEstimate =
        row.isMissingHistory ||
        m >= 4 || // Energisa reajuste 2027 estimado
        (includeFlags && flagConf.addPerKwh > 0) ||
        consumptionGrowthPct !== 0;

      return {
        month: m,
        monthName: MONTH_NAMES[idx],
        monthShort: MONTH_SHORT[idx],
        baseYear: row.baseYear,
        isMissingHistory: row.isMissingHistory,
        billCount: row.billCount,
        baseTotalKwh,
        projTotalKwh,
        baseTotalCost,
        baseEnergisaCost,
        baseElektroCost,
        projEnergisaNoFlag,
        projElektroNoFlag,
        projEnergisaTotal,
        projElektroTotal,
        energisaMultiplier,
        elektroMultiplier,
        energisaRuleLabel,
        elektroRuleLabel,
        flagKey,
        flagLabel: flagConf.shortLabel,
        flagImpactTotal,
        tariffAdjustmentImpact,
        projGrandTotal,
        variationPct,
        isProjectedWithEstimate,
      };
    });

    const totals = rows.reduce(
      (acc, r) => ({
        baseTotalKwh: acc.baseTotalKwh + r.baseTotalKwh,
        projTotalKwh: acc.projTotalKwh + r.projTotalKwh,
        baseTotalCost: acc.baseTotalCost + r.baseTotalCost,
        baseEnergisaCost: acc.baseEnergisaCost + r.baseEnergisaCost,
        baseElektroCost: acc.baseElektroCost + r.baseElektroCost,
        projEnergisaTotal: acc.projEnergisaTotal + r.projEnergisaTotal,
        projElektroTotal: acc.projElektroTotal + r.projElektroTotal,
        tariffAdjustmentImpact:
          acc.tariffAdjustmentImpact + r.tariffAdjustmentImpact,
        flagImpactTotal: acc.flagImpactTotal + r.flagImpactTotal,
        projGrandTotal: acc.projGrandTotal + r.projGrandTotal,
      }),
      {
        baseTotalKwh: 0,
        projTotalKwh: 0,
        baseTotalCost: 0,
        baseEnergisaCost: 0,
        baseElektroCost: 0,
        projEnergisaTotal: 0,
        projElektroTotal: 0,
        tariffAdjustmentImpact: 0,
        flagImpactTotal: 0,
        projGrandTotal: 0,
      }
    );

    const totalVariationPct =
      totals.baseTotalCost > 0
        ? ((totals.projGrandTotal - totals.baseTotalCost) / totals.baseTotalCost) *
          100
        : 0;

    return {
      rows,
      totals,
      totalVariationPct,
      diagnostics: {
        totalBillsUsed,
        energisaBillCount,
        elektroBillCount,
        inferredUtilityCount,
        estimatedConsumptionCount,
        zeroCostBillsSkipped,
        totalFreeMarketBills,
        totalCaptiveBills,
        availableMonthsCount: availableMonthsBase.length,
        missingMonthsList,
        yearsFound: Array.from(yearsFoundSet).sort((a, b) => a - b),
        avgTaxRate,
      },
    };
  }, [
    bills,
    selectedGerencia,
    getGerencia,
    getCidade,
    formatMonth,
    getMonthNumber,
    parseValue,
    freeMarketUcs,
    energisa2027Pct,
    elektro2027Pct,
    consumptionGrowthPct,
    apply2026CarryOver,
    includeFlags,
    monthlyFlags,
  ]);

  const handleFlagChange = (monthIndex: number, newFlag: TariffFlagKey) => {
    setMonthlyFlags((prev) => {
      const next = [...prev];
      next[monthIndex] = newFlag;
      return next;
    });
  };

  const handleExportExcel = () => {
    if (projection.diagnostics.totalBillsUsed === 0) {
      showAlert(
        "Exportação Indisponível",
        "Importe faturas concluídas para gerar e exportar a dotação orçamentária de 2027."
      );
      return;
    }

    const monthlySheet = projection.rows.map((r) => ({
      "Mês (2027)": `${r.monthName} / 2027`,
      "Origem da Base": r.isMissingHistory
        ? "Estimado pela média (sem histórico)"
        : `Faturas reais (${r.baseYear})`,
      "Status da Projeção": "ESTIMATIVA ORÇAMENTÁRIA",
      "Consumo Projetado (kWh)": Math.round(r.projTotalKwh * 100) / 100,
      "Base Histórica Total (R$)": Math.round(r.baseTotalCost * 100) / 100,
      "Energisa MS Base (R$)": Math.round(r.baseEnergisaCost * 100) / 100,
      "Regra Energisa MS": r.energisaRuleLabel,
      "Energisa MS 2027 (R$)": Math.round(r.projEnergisaTotal * 100) / 100,
      "Elektro Base (R$)": Math.round(r.baseElektroCost * 100) / 100,
      "Regra Elektro": r.elektroRuleLabel,
      "Elektro 2027 (R$)": Math.round(r.projElektroTotal * 100) / 100,
      "Bandeira Estimada 2027": includeFlags ? r.flagLabel : "Desativada",
      "Impacto Bandeira (R$)": Math.round(r.flagImpactTotal * 100) / 100,
      "Dotação Prevista 2027 (R$)": Math.round(r.projGrandTotal * 100) / 100,
      "Variação vs Base (%)": Math.round(r.variationPct * 100) / 100,
    }));

    monthlySheet.push({
      "Mês (2027)": "TOTAL ANUAL 2027",
      "Origem da Base": `${projection.diagnostics.availableMonthsCount}/12 meses com histórico`,
      "Status da Projeção": "ESTIMATIVA ORÇAMENTÁRIA",
      "Consumo Projetado (kWh)": Math.round(projection.totals.projTotalKwh * 100) / 100,
      "Base Histórica Total (R$)": Math.round(projection.totals.baseTotalCost * 100) / 100,
      "Energisa MS Base (R$)": Math.round(projection.totals.baseEnergisaCost * 100) / 100,
      "Regra Energisa MS": `Abr/27: +${energisa2027Pct.toFixed(2)}% (est.)`,
      "Energisa MS 2027 (R$)": Math.round(projection.totals.projEnergisaTotal * 100) / 100,
      "Elektro Base (R$)": Math.round(projection.totals.baseElektroCost * 100) / 100,
      "Regra Elektro": `RTP Ago/27: +${elektro2027Pct.toFixed(2)}% (est.)`,
      "Elektro 2027 (R$)": Math.round(projection.totals.projElektroTotal * 100) / 100,
      "Bandeira Estimada 2027": includeFlags ? "Conforme sazonalidade" : "Desativada",
      "Impacto Bandeira (R$)": Math.round(projection.totals.flagImpactTotal * 100) / 100,
      "Dotação Prevista 2027 (R$)": Math.round(projection.totals.projGrandTotal * 100) / 100,
      "Variação vs Base (%)": Math.round(projection.totalVariationPct * 100) / 100,
    });

    const premissasSheet = [
      {
        Parâmetro: "Cenário Ativo",
        Valor: SCENARIO_PRESETS[scenario].label,
        Natureza: "Configuração do Usuário",
        Observação: SCENARIO_PRESETS[scenario].description,
      },
      {
        Parâmetro: "Escopo de Gerência",
        Valor: selectedGerencia === "all" ? "Todas as Gerências" : selectedGerencia,
        Natureza: "Filtro",
        Observação: `${projection.diagnostics.totalBillsUsed} faturas válidas analisadas`,
      },
      {
        Parâmetro: "Energisa MS — Tarifa Ref. B1 (sem impostos)",
        Valor: `R$ ${OFFICIAL_REFERENCE.energisa.tarifaSemImpostosKwh.toFixed(4)}/kWh`,
        Natureza: "Dado Verificado",
        Observação:
          "Fonte: https://calculadoraenergia.com.br/tarifa/energisa-ms (TUSD R$ 0,662 + TE R$ 0,325; vigência 24/04/2026; ICMS MS 17% por dentro)",
      },
      {
        Parâmetro: "Energisa MS — Reajuste Oficial 2026 (Abr/2026)",
        Valor: `+${OFFICIAL_REFERENCE.energisa.reajuste2026Medio.toFixed(2)}% médio`,
        Natureza: "Oficial ANEEL (REH 3.582/2026)",
        Observação:
          "BT +11,98% | AT +12,39%. Incluiu diferimento regulatório de ~R$ 21 milhões.",
      },
      {
        Parâmetro: "Energisa MS — Reajuste Projetado Abr/2027 (RTA)",
        Valor: `+${energisa2027Pct.toFixed(2)}%`,
        Natureza: "ESTIMATIVA (não oficial)",
        Observação:
          "2027 é ano de Reajuste Tarifário Anual (próxima RTP em 2028). Baseado em IPCA Focus 2027 (5,32%) + CDE + reversão parcial do diferimento de 2026.",
      },
      {
        Parâmetro: "Neoenergia Elektro — Tarifa Ref. B1/B3 (sem impostos)",
        Valor: `R$ ${OFFICIAL_REFERENCE.elektro.tarifaSemImpostosKwh.toFixed(4)}/kWh`,
        Natureza: "Dado Verificado",
        Observação:
          "Fonte: https://calculadoraenergia.com.br/tarifa/elektro (TUSD R$ 0,565 + TE R$ 0,326)",
      },
      {
        Parâmetro: "Neoenergia Elektro — Reajuste Oficial 2026 (27/08/2026)",
        Valor: `+${OFFICIAL_REFERENCE.elektro.reajuste2026Medio.toFixed(2)}% médio`,
        Natureza: "Oficial ANEEL",
        Observação: "BT +12,19% | AT +4,10%.",
      },
      {
        Parâmetro: "Neoenergia Elektro — Revisão Tarifária Ago/2027 (RTP)",
        Valor: `+${elektro2027Pct.toFixed(2)}%`,
        Natureza: "ESTIMATIVA (não oficial)",
        Observação:
          "2027 é ano de Revisão Tarifária Periódica quadrienal (ciclo 2023–2027). Vigência em 27/08 com efeito mensal pleno a partir de Setembro/2027.",
      },
      {
        Parâmetro: "Carregamento (efeito-base) dos reajustes oficiais de 2026",
        Valor: apply2026CarryOver ? "Ativado" : "Desativado",
        Natureza: "Premissa Técnica",
        Observação:
          "Aplica +12,11% (Jan–Mar Energisa) e +9,58% (Jan–Ago Elektro) quando a fatura histórica é anterior à vigência do reajuste de 2026.",
      },
      {
        Parâmetro: "Bandeiras Tarifárias ANEEL (valores sem tributos)",
        Valor: "Verde R$ 0 | Amarela R$ 0,01885 | Verm. P1 R$ 0,04463 | Verm. P2 R$ 0,07877 /kWh",
        Natureza: "Valores Oficiais ANEEL / Acionamento 2027 ESTIMADO",
        Observação: `Aplicado apenas ao consumo do Mercado Cativo com carga tributária efetiva estimada de ${(projection.diagnostics.avgTaxRate * 100).toFixed(1)}%.`,
      },
      {
        Parâmetro: "Dados Não Verificados / Ressalvas",
        Valor: "Índices oficiais de 2027 inexistentes",
        Natureza: "Ressalva",
        Observação:
          "Índices de 2027 ainda não foram homologados pela ANEEL. Reajustes ordinários de 2024 e nº da REH Elektro 2026 não foram confirmados nas fontes consultadas.",
      },
    ];

    const wb = XLSX.utils.book_new();
    const wsMonthly = XLSX.utils.json_to_sheet(monthlySheet);
    wsMonthly["!cols"] = [
      { wch: 20 },
      { wch: 30 },
      { wch: 24 },
      { wch: 22 },
      { wch: 22 },
      { wch: 20 },
      { wch: 24 },
      { wch: 22 },
      { wch: 20 },
      { wch: 24 },
      { wch: 22 },
      { wch: 20 },
      { wch: 20 },
      { wch: 24 },
      { wch: 18 },
    ];
    const wsPremissas = XLSX.utils.json_to_sheet(premissasSheet);
    wsPremissas["!cols"] = [
      { wch: 42 },
      { wch: 32 },
      { wch: 28 },
      { wch: 70 },
    ];

    XLSX.utils.book_append_sheet(wb, wsMonthly, "Dotação 2027 Mensal");
    XLSX.utils.book_append_sheet(wb, wsPremissas, "Premissas e Fontes");

    const gerenciaSlug =
      selectedGerencia === "all"
        ? "geral"
        : selectedGerencia.toLowerCase().replace(/[^a-z0-9]+/g, "_");
    XLSX.writeFile(
      wb,
      `dotacao_orcamentaria_2027_${gerenciaSlug}_${new Date().toISOString().split("T")[0]}.xlsx`
    );
  };

  const chartData = useMemo(
    () =>
      projection.rows.map((r) => ({
        mes: r.monthShort,
        "Base Histórica": Math.round(r.baseTotalCost),
        "Energisa MS 2027": Math.round(r.projEnergisaNoFlag),
        "Elektro 2027": Math.round(r.projElektroNoFlag),
        "Bandeiras 2027": Math.round(r.flagImpactTotal),
        "Dotação Total 2027": Math.round(r.projGrandTotal),
      })),
    [projection.rows]
  );

  const hasData = projection.diagnostics.totalBillsUsed > 0;
  const energisaShare =
    projection.totals.projGrandTotal > 0
      ? (projection.totals.projEnergisaTotal / projection.totals.projGrandTotal) *
        100
      : 0;
  const elektroShare =
    projection.totals.projGrandTotal > 0
      ? (projection.totals.projElektroTotal / projection.totals.projGrandTotal) *
        100
      : 0;

  return (
    <div className="py-8 space-y-8">
      {/* Cabeçalho e Controles Principais */}
      <div className="flex flex-col xl:flex-row xl:items-end justify-between gap-6 border-b border-slate-200 pb-6">
        <div className="space-y-1.5 max-w-3xl">
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 font-medium">
            <span>Planejamento Orçamentário</span>
            <span aria-hidden="true">·</span>
            <span>Exercício 2027</span>
            <span aria-hidden="true">·</span>
            <span>Mato Grosso do Sul (Energisa MS &amp; Neoenergia Elektro)</span>
          </div>
          <h2 className="text-3xl font-display font-bold text-sanesul-primary tracking-tight">
            Dotação Orçamentária 2027
          </h2>
          <p className="text-sm text-slate-600 leading-relaxed">
            Previsão mensal de despesas com energia elétrica baseada na sazonalidade
            real das faturas importadas, combinada às datas-base regulatórias da ANEEL
            e a estimativas transparentes de reajuste e bandeiras para 2027.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-3 shrink-0">
          {/* Filtro por Gerência */}
          <div className="flex items-center gap-2 bg-white px-3.5 py-2 rounded-xl border border-slate-200">
            <Building2 size={15} className="text-slate-500 shrink-0" />
            <select
              value={selectedGerencia}
              onChange={(e) => setSelectedGerencia(e.target.value)}
              className="bg-transparent text-xs font-semibold text-slate-700 outline-none cursor-pointer"
              aria-label="Filtrar por Gerência"
            >
              <option value="all">Todas as Gerências</option>
              {availableGerencias.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>
          </div>

          {/* Seletor de Cenários */}
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/80">
            {(["otimista", "base", "conservador"] as ScenarioKey[]).map((key) => (
              <button
                key={key}
                onClick={() => applyPreset(key)}
                className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 ${
                  scenario === key
                    ? "bg-white text-sanesul-primary shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                {key === "base" ? "Base" : SCENARIO_PRESETS[key].label}
              </button>
            ))}
          </div>

          {/* Ação Principal: Exportar Excel */}
          <button
            onClick={handleExportExcel}
            className="flex items-center gap-2 bg-sanesul-primary text-white px-4 py-2 rounded-xl text-xs font-semibold hover:bg-sanesul-primary/90 transition-colors whitespace-nowrap shrink-0"
          >
            <Download size={15} />
            Exportar Excel 2027
          </button>
        </div>
      </div>

      {/* Aviso Claro de Natureza Estimativa */}
      <div className="bg-amber-50/70 border border-amber-200 rounded-2xl px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div className="flex items-start gap-3">
          <AlertTriangle size={18} className="text-amber-700 shrink-0 mt-0.5" />
          <div className="text-xs text-amber-950 leading-relaxed">
            <span className="font-bold">Atenção — Projeção Estimativa:</span>{" "}
            A ANEEL ainda não homologou os índices tarifários de 2027 nem o acionamento
            mensal das bandeiras de 2027. Os valores abaixo combinam{" "}
            <span className="font-semibold">reajustes oficiais já vigentes de 2026</span>{" "}
            (Energisa MS +12,11% e Elektro +9,58%) com{" "}
            <span className="font-semibold">premissas estimadas e ajustáveis para 2027</span>.
          </div>
        </div>
        <a
          href="https://calculadoraenergia.com.br/tarifa/energisa-ms"
          target="_blank"
          rel="noopener noreferrer"
          className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-900 hover:text-sanesul-primary underline underline-offset-2 whitespace-nowrap shrink-0"
        >
          Fonte Energisa MS
          <ExternalLink size={13} />
        </a>
      </div>

      {!hasData ? (
        /* Estado Vazio Transparente */
        <div className="bg-white border border-slate-200 rounded-2xl p-12 text-center space-y-4">
          <div className="w-12 h-12 rounded-2xl bg-slate-100 text-slate-500 mx-auto flex items-center justify-center">
            <FileSpreadsheet size={24} />
          </div>
          <div className="space-y-1 max-w-lg mx-auto">
            <h3 className="text-lg font-bold text-slate-900">
              Nenhuma fatura histórica disponível para projetar 2027
            </h3>
            <p className="text-sm text-slate-600">
              Importe ou sincronize as faturas concluídas de energia elétrica (Energisa
              MS e Elektro) para que a dotação de 2027 calcule automaticamente a
              sazonalidade mensal e os impactos tarifários.
            </p>
          </div>
          <button
            onClick={onGoToFaturas}
            className="inline-flex items-center gap-2 px-5 py-2.5 bg-sanesul-primary text-white text-xs font-semibold rounded-xl hover:bg-sanesul-primary/90 transition-colors"
          >
            Ir para Gestão de Faturas
          </button>
        </div>
      ) : (
        <>
          {/* Faixa de 4 KPIs Executivos */}
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
            <div className="bg-white border border-slate-200 rounded-2xl p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between text-xs text-slate-500">
                <span className="font-semibold text-slate-600">
                  Dotação Total Prevista 2027
                </span>
                <span className="font-medium text-amber-700">Estimativa</span>
              </div>
              <div className="mt-3 text-2xl font-display font-bold text-sanesul-primary tabular-nums">
                {formatBRL(projection.totals.projGrandTotal)}
              </div>
              <div className="mt-2 text-xs text-slate-500 tabular-nums">
                Base histórica: {formatBRL(projection.totals.baseTotalCost)} ·{" "}
                <span className="font-semibold text-slate-800">
                  {projection.totalVariationPct >= 0 ? "+" : ""}
                  {formatNum(projection.totalVariationPct, 2)}%
                </span>
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-2xl p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between text-xs text-slate-500">
                <span className="font-semibold text-slate-600">
                  Energisa MS (2027)
                </span>
                <span className="tabular-nums">
                  {formatNum(energisaShare, 1)}% do total
                </span>
              </div>
              <div className="mt-3 text-2xl font-display font-bold text-slate-900 tabular-nums">
                {formatBRL(projection.totals.projEnergisaTotal)}
              </div>
              <div className="mt-2 text-xs text-slate-500 tabular-nums">
                RTA Abr/27 est.: +{formatNum(energisa2027Pct, 2)}% · Base{" "}
                {formatBRL(projection.totals.baseEnergisaCost)}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-2xl p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between text-xs text-slate-500">
                <span className="font-semibold text-slate-600">
                  Neoenergia Elektro (2027)
                </span>
                <span className="tabular-nums">
                  {formatNum(elektroShare, 1)}% do total
                </span>
              </div>
              <div className="mt-3 text-2xl font-display font-bold text-slate-900 tabular-nums">
                {formatBRL(projection.totals.projElektroTotal)}
              </div>
              <div className="mt-2 text-xs text-slate-500 tabular-nums">
                RTP Ago/27 est.: +{formatNum(elektro2027Pct, 2)}% · Base{" "}
                {formatBRL(projection.totals.baseElektroCost)}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-2xl p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between text-xs text-slate-500">
                <span className="font-semibold text-slate-600">
                  Impacto Reajustes + Bandeiras
                </span>
                <span className="tabular-nums">
                  {formatNum(projection.totals.projTotalKwh / 1000, 1)} MWh
                </span>
              </div>
              <div className="mt-3 text-2xl font-display font-bold text-slate-900 tabular-nums">
                +
                {formatBRL(
                  projection.totals.tariffAdjustmentImpact +
                    projection.totals.flagImpactTotal
                )}
              </div>
              <div className="mt-2 text-xs text-slate-500 tabular-nums">
                Tarifas: {formatBRL(projection.totals.tariffAdjustmentImpact)} ·
                Bandeiras: {formatBRL(projection.totals.flagImpactTotal)}
              </div>
            </div>
          </div>

          {/* Painel de Premissas Tarifárias Interativas */}
          <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
              <div className="flex items-center gap-2.5">
                <SlidersHorizontal size={16} className="text-sanesul-primary" />
                <h3 className="text-sm font-bold text-slate-900">
                  Premissas Tarifárias por Concessionária (Editáveis)
                </h3>
              </div>
              <button
                onClick={() => applyPreset("base")}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-600 hover:text-sanesul-primary transition-colors"
              >
                <RefreshCw size={13} />
                Restaurar cenário base
              </button>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
              {/* Energisa MS */}
              <div className="p-6 space-y-4">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <h4 className="text-base font-bold text-slate-900">
                      Energisa Mato Grosso do Sul (Energisa MS)
                    </h4>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Data-base: Abril · 2027 é ano de Reajuste Tarifário Anual (próxima RTP em 2028)
                    </p>
                  </div>
                  <span className="text-xs font-semibold text-amber-700 whitespace-nowrap">
                    2027: Estimativa
                  </span>
                </div>

                <div className="grid grid-cols-2 gap-4 pt-1 text-xs">
                  <div>
                    <div className="text-slate-500">Tarifa B1 ref. (sem impostos)</div>
                    <div className="font-bold text-slate-900 tabular-nums mt-0.5">
                      R$ 0,9866/kWh{" "}
                      <span className="font-normal text-slate-500">
                        (c/ ICMS 17%: R$ 1,1887)
                      </span>
                    </div>
                  </div>
                  <div>
                    <div className="text-slate-500">Último oficial (REH 3.582/2026)</div>
                    <div className="font-bold text-slate-900 tabular-nums mt-0.5">
                      +12,11% médio{" "}
                      <span className="font-normal text-slate-500">
                        (24/04/2026)
                      </span>
                    </div>
                  </div>
                </div>

                <div className="pt-2 border-t border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <label
                      htmlFor="energisa-2027-pct"
                      className="text-xs font-semibold text-slate-800 block"
                    >
                      Reajuste projetado para Abril/2027 (%)
                    </label>
                    <span className="text-[11px] text-slate-500">
                      Aplicado de Abr a Dez/2027 (IPCA Focus 5,32% + CDE + diferimento 2026)
                    </span>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <input
                      id="energisa-2027-pct"
                      type="number"
                      step="0.1"
                      min="-20"
                      max="40"
                      value={energisa2027Pct}
                      onChange={(e) =>
                        setEnergisa2027Pct(parseFloat(e.target.value) || 0)
                      }
                      className="w-24 px-3 py-1.5 text-right text-sm font-bold text-sanesul-primary tabular-nums bg-slate-50 border border-slate-300 rounded-lg focus:outline-none focus:border-sanesul-primary"
                    />
                    <span className="text-xs font-semibold text-slate-600">%</span>
                  </div>
                </div>
              </div>

              {/* Neoenergia Elektro */}
              <div className="p-6 space-y-4">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <h4 className="text-base font-bold text-slate-900">
                      Neoenergia Elektro (Leste de MS)
                    </h4>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Data-base: 27 de Agosto · 2027 é ano de Revisão Tarifária Periódica (ciclo 2023–2027)
                    </p>
                  </div>
                  <span className="text-xs font-semibold text-amber-700 whitespace-nowrap">
                    2027: Estimativa
                  </span>
                </div>

                <div className="grid grid-cols-2 gap-4 pt-1 text-xs">
                  <div>
                    <div className="text-slate-500">Tarifa B1/B3 ref. (sem impostos)</div>
                    <div className="font-bold text-slate-900 tabular-nums mt-0.5">
                      R$ 0,8920/kWh{" "}
                      <span className="font-normal text-slate-500">
                        (TUSD 0,565 + TE 0,326)
                      </span>
                    </div>
                  </div>
                  <div>
                    <div className="text-slate-500">Último oficial (Ago/2026)</div>
                    <div className="font-bold text-slate-900 tabular-nums mt-0.5">
                      +9,58% médio{" "}
                      <span className="font-normal text-slate-500">
                        (27/08/2026)
                      </span>
                    </div>
                  </div>
                </div>

                <div className="pt-2 border-t border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <label
                      htmlFor="elektro-2027-pct"
                      className="text-xs font-semibold text-slate-800 block"
                    >
                      Revisão Tarifária (RTP) projetada Ago/2027 (%)
                    </label>
                    <span className="text-[11px] text-slate-500">
                      Efeito mensal pleno de Set a Dez/2027 (IPCA Focus + encargos + revisão BRR)
                    </span>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <input
                      id="elektro-2027-pct"
                      type="number"
                      step="0.1"
                      min="-20"
                      max="40"
                      value={elektro2027Pct}
                      onChange={(e) =>
                        setElektro2027Pct(parseFloat(e.target.value) || 0)
                      }
                      className="w-24 px-3 py-1.5 text-right text-sm font-bold text-sanesul-primary tabular-nums bg-slate-50 border border-slate-300 rounded-lg focus:outline-none focus:border-sanesul-primary"
                    />
                    <span className="text-xs font-semibold text-slate-600">%</span>
                  </div>
                </div>
              </div>
            </div>

            {/* Barra de Parâmetros Adicionais */}
            <div className="px-6 py-3.5 bg-slate-50/70 border-t border-slate-200 flex flex-wrap items-center justify-between gap-4 text-xs">
              <div className="flex flex-wrap items-center gap-6">
                <label className="inline-flex items-center gap-2 cursor-pointer text-slate-700 font-medium">
                  <input
                    type="checkbox"
                    checked={apply2026CarryOver}
                    onChange={(e) => setApply2026CarryOver(e.target.checked)}
                    className="rounded border-slate-300 text-sanesul-primary focus:ring-sanesul-primary"
                  />
                  <span>
                    Aplicar carregamento oficial de 2026 (Jan–Mar Energisa +12,11% e
                    Jan–Ago Elektro +9,58%)
                  </span>
                </label>

                <label className="inline-flex items-center gap-2 cursor-pointer text-slate-700 font-medium">
                  <input
                    type="checkbox"
                    checked={includeFlags}
                    onChange={(e) => setIncludeFlags(e.target.checked)}
                    className="rounded border-slate-300 text-sanesul-primary focus:ring-sanesul-primary"
                  />
                  <span>Incluir bandeiras tarifárias estimadas (Mercado Cativo)</span>
                </label>
              </div>

              <div className="flex items-center gap-2">
                <label
                  htmlFor="growth-2027-pct"
                  className="text-slate-600 font-medium"
                >
                  Crescimento vegetativo de consumo:
                </label>
                <input
                  id="growth-2027-pct"
                  type="number"
                  step="0.5"
                  min="-20"
                  max="30"
                  value={consumptionGrowthPct}
                  onChange={(e) =>
                    setConsumptionGrowthPct(parseFloat(e.target.value) || 0)
                  }
                  className="w-16 px-2 py-1 text-right font-bold text-slate-800 tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sanesul-primary"
                />
                <span className="text-slate-600 font-semibold">%</span>
              </div>
            </div>
          </div>

          {/* Gráfico Mensal Comparativo (Base Histórica vs Dotação 2027) */}
          <div className="bg-white border border-slate-200 rounded-2xl p-6 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Evolução Mensal Projetada — Janeiro a Dezembro de 2027
                </h3>
                <p className="text-xs text-slate-500">
                  Composição da dotação prevista (Energisa MS + Elektro + Bandeiras)
                  comparada à curva sazonal histórica de despesas.
                </p>
              </div>
              <div className="text-xs text-slate-500 tabular-nums">
                Pico mensal previsto:{" "}
                <span className="font-bold text-slate-800">
                  {formatBRL(
                    Math.max(...projection.rows.map((r) => r.projGrandTotal), 0)
                  )}
                </span>
              </div>
            </div>

            <div className="h-[320px] w-full">
              <ResponsiveContainer width="100%" height="100%">
                <ComposedChart
                  data={chartData}
                  margin={{ top: 10, right: 16, left: 10, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                  <XAxis
                    dataKey="mes"
                    tick={{ fontSize: 12, fill: "#475569" }}
                    axisLine={{ stroke: "#cbd5e1" }}
                  />
                  <YAxis
                    tick={{ fontSize: 11, fill: "#475569" }}
                    axisLine={{ stroke: "#cbd5e1" }}
                    tickFormatter={(v) =>
                      v >= 1_000_000
                        ? `R$ ${(v / 1_000_000).toFixed(1)}M`
                        : v >= 1_000
                          ? `R$ ${(v / 1_000).toFixed(0)}k`
                          : `R$ ${v}`
                    }
                  />
                  <Tooltip
                    formatter={(value: any, name: string) => [
                      formatBRL(Number(value) || 0),
                      name,
                    ]}
                    contentStyle={{
                      borderRadius: "12px",
                      border: "1px solid #e2e8f0",
                      fontSize: "12px",
                    }}
                  />
                  <Legend wrapperStyle={{ fontSize: "12px", paddingTop: "8px" }} />
                  <Bar
                    dataKey="Energisa MS 2027"
                    stackId="dotacao"
                    fill="#004a80"
                    radius={[0, 0, 0, 0]}
                  />
                  <Bar
                    dataKey="Elektro 2027"
                    stackId="dotacao"
                    fill="#0284c7"
                    radius={[0, 0, 0, 0]}
                  />
                  <Bar
                    dataKey="Bandeiras 2027"
                    stackId="dotacao"
                    fill="#d97706"
                    radius={[4, 4, 0, 0]}
                  />
                  <Line
                    type="monotone"
                    dataKey="Base Histórica"
                    stroke="#64748b"
                    strokeWidth={2}
                    strokeDasharray="5 4"
                    dot={{ r: 3, fill: "#64748b" }}
                  />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>

          {/* Tabela Principal: Previsão Orçamentária Mensal Detalhada de 2027 */}
          <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Previsão Orçamentária Mensal Detalhada — 2027
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Todos os valores de 2027 são estimativas orçamentárias. Você pode
                  ajustar a bandeira tarifária estimada diretamente em cada mês.
                </p>
              </div>
              <div className="text-xs text-slate-500 tabular-nums">
                12 meses · Carga tributária efetiva estimada p/ bandeiras:{" "}
                <span className="font-semibold text-slate-700">
                  {formatNum(projection.diagnostics.avgTaxRate * 100, 1)}%
                </span>
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-white text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                    <th className="px-4 py-3.5">Mês / 2027</th>
                    <th className="px-4 py-3.5 text-right">Consumo Proj. (kWh)</th>
                    <th className="px-4 py-3.5 text-right">Base Histórica (R$)</th>
                    <th className="px-4 py-3.5 text-right">Energisa MS 2027</th>
                    <th className="px-4 py-3.5 text-right">Elektro 2027</th>
                    <th className="px-4 py-3.5 text-center">Bandeira 2027 (Est.)</th>
                    <th className="px-4 py-3.5 text-right">Impacto Bandeira</th>
                    <th className="px-4 py-3.5 text-right">Dotação 2027 (Est.)</th>
                    <th className="px-4 py-3.5 text-right">Var. %</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {projection.rows.map((r, idx) => (
                    <tr
                      key={r.month}
                      className="hover:bg-slate-50/80 transition-colors"
                    >
                      <td className="px-4 py-3.5 whitespace-nowrap">
                        <div className="font-bold text-slate-900">
                          {r.monthName}
                        </div>
                        <div className="text-[11px] text-slate-500">
                          {r.isMissingHistory ? (
                            <span className="text-amber-700 font-medium">
                              Sem histórico · média mensal
                            </span>
                          ) : (
                            <span>
                              Base {r.baseYear} · {r.billCount} faturas
                            </span>
                          )}
                        </div>
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums text-slate-700 whitespace-nowrap">
                        {formatNum(Math.round(r.projTotalKwh))}
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums text-slate-600 whitespace-nowrap">
                        {formatBRL(r.baseTotalCost)}
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums whitespace-nowrap">
                        <div className="font-semibold text-slate-900">
                          {formatBRL(r.projEnergisaNoFlag)}
                        </div>
                        <div className="text-[11px] text-slate-500">
                          {r.energisaRuleLabel}
                        </div>
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums whitespace-nowrap">
                        <div className="font-semibold text-slate-900">
                          {formatBRL(r.projElektroNoFlag)}
                        </div>
                        <div className="text-[11px] text-slate-500">
                          {r.baseElektroCost > 0
                            ? r.elektroRuleLabel
                            : "Sem faturas Elektro"}
                        </div>
                      </td>

                      <td className="px-4 py-3.5 text-center whitespace-nowrap">
                        <select
                          value={r.flagKey}
                          disabled={!includeFlags}
                          onChange={(e) =>
                            handleFlagChange(idx, e.target.value as TariffFlagKey)
                          }
                          className={`text-xs font-semibold bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 outline-none cursor-pointer disabled:opacity-40 ${
                            TARIFF_FLAGS[r.flagKey].textColor
                          }`}
                          aria-label={`Bandeira tarifária estimada para ${r.monthName} de 2027`}
                        >
                          <option value="verde">Verde</option>
                          <option value="amarela">Amarela</option>
                          <option value="vermelha1">Vermelha P1</option>
                          <option value="vermelha2">Vermelha P2</option>
                        </select>
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums text-slate-700 whitespace-nowrap">
                        {r.flagImpactTotal > 0 ? (
                          <span className="text-amber-800 font-medium">
                            +{formatBRL(r.flagImpactTotal)}
                          </span>
                        ) : (
                          <span className="text-slate-400">R$ 0,00</span>
                        )}
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums whitespace-nowrap">
                        <div className="font-bold text-sanesul-primary">
                          {formatBRL(r.projGrandTotal)}
                        </div>
                        <div className="text-[10px] text-amber-700 font-medium">
                          Estimado
                        </div>
                      </td>

                      <td className="px-4 py-3.5 text-right tabular-nums whitespace-nowrap">
                        <span
                          className={`text-xs font-semibold ${
                            r.variationPct > 12
                              ? "text-rose-700"
                              : r.variationPct > 0
                                ? "text-slate-800"
                                : "text-emerald-700"
                          }`}
                        >
                          {r.variationPct >= 0 ? "+" : ""}
                          {formatNum(r.variationPct, 1)}%
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-50 border-t-2 border-slate-300 font-bold text-sm">
                  <tr>
                    <td className="px-4 py-4 text-slate-900 whitespace-nowrap">
                      TOTAL ANUAL 2027
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                      {formatNum(Math.round(projection.totals.projTotalKwh))}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-slate-700 whitespace-nowrap">
                      {formatBRL(projection.totals.baseTotalCost)}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                      {formatBRL(
                        projection.rows.reduce(
                          (s, r) => s + r.projEnergisaNoFlag,
                          0
                        )
                      )}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                      {formatBRL(
                        projection.rows.reduce(
                          (s, r) => s + r.projElektroNoFlag,
                          0
                        )
                      )}
                    </td>
                    <td className="px-4 py-4 text-center text-xs font-semibold text-slate-500 whitespace-nowrap">
                      {includeFlags ? "Sazonal" : "Desativada"}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-amber-800 whitespace-nowrap">
                      +{formatBRL(projection.totals.flagImpactTotal)}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-sanesul-primary text-base whitespace-nowrap">
                      {formatBRL(projection.totals.projGrandTotal)}
                    </td>
                    <td className="px-4 py-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                      {projection.totalVariationPct >= 0 ? "+" : ""}
                      {formatNum(projection.totalVariationPct, 2)}%
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Metodologia, Diagnóstico de Dados e Fontes */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* Bloco 1: Auditoria da Base Histórica e Dados Faltantes */}
            <div className="bg-white border border-slate-200 rounded-2xl p-6 space-y-4">
              <div className="flex items-center gap-2">
                <Info size={16} className="text-sanesul-primary shrink-0" />
                <h3 className="text-base font-bold text-slate-900">
                  Diagnóstico da Base de Dados e Premissas Assumidas
                </h3>
              </div>

              <div className="divide-y divide-slate-100 text-xs text-slate-700">
                <div className="py-3 flex justify-between gap-4">
                  <span className="text-slate-500">Faturas válidas utilizadas</span>
                  <span className="font-semibold text-slate-900 tabular-nums text-right">
                    {formatNum(projection.diagnostics.totalBillsUsed)} faturas (Energisa:{" "}
                    {formatNum(projection.diagnostics.energisaBillCount)} · Elektro:{" "}
                    {formatNum(projection.diagnostics.elektroBillCount)})
                  </span>
                </div>

                <div className="py-3 flex justify-between gap-4">
                  <span className="text-slate-500">Anos históricos encontrados</span>
                  <span className="font-semibold text-slate-900 tabular-nums">
                    {projection.diagnostics.yearsFound.join(", ") || "—"}
                  </span>
                </div>

                <div className="py-3 flex justify-between gap-4">
                  <span className="text-slate-500">
                    Cobertura sazonal (meses com histórico)
                  </span>
                  <span className="font-semibold text-slate-900 tabular-nums">
                    {projection.diagnostics.availableMonthsCount} de 12 meses
                  </span>
                </div>

                <div className="py-3 flex justify-between gap-4">
                  <span className="text-slate-500">
                    Mercado Cativo vs. Mercado Livre
                  </span>
                  <span className="font-semibold text-slate-900 tabular-nums text-right">
                    Cativo: {formatNum(projection.diagnostics.totalCaptiveBills)} · Livre:{" "}
                    {formatNum(projection.diagnostics.totalFreeMarketBills)} faturas
                  </span>
                </div>
              </div>

              {/* Tratamento explícito de lacunas */}
              <div className="pt-2 space-y-2.5 text-xs leading-relaxed text-slate-600">
                <div className="font-bold text-slate-800">
                  Dados faltantes detectados e critérios adotados:
                </div>

                {projection.diagnostics.missingMonthsList.length > 0 ? (
                  <p>
                    <span className="font-semibold text-amber-800">
                      Meses sem histórico ({projection.diagnostics.missingMonthsList.length}):
                    </span>{" "}
                    {projection.diagnostics.missingMonthsList.join(", ")}. Para estes
                    meses, assumiu-se a média mensal dos{" "}
                    {projection.diagnostics.availableMonthsCount} meses disponíveis na
                    base como consumo e despesa-base antes dos reajustes de 2027.
                  </p>
                ) : (
                  <p className="flex items-start gap-1.5 text-emerald-800">
                    <CheckCircle2 size={14} className="shrink-0 mt-0.5" />
                    <span>
                      Todos os 12 meses do calendário possuem histórico real de faturas,
                      preservando integralmente a sazonalidade mensal observada.
                    </span>
                  </p>
                )}

                {projection.diagnostics.inferredUtilityCount > 0 && (
                  <p>
                    <span className="font-semibold text-amber-800">
                      Concessionária ausente em{" "}
                      {formatNum(projection.diagnostics.inferredUtilityCount)} faturas:
                    </span>{" "}
                    atribuída automaticamente como{" "}
                    <span className="font-semibold">Neoenergia Elektro</span> para
                    municípios do leste de MS (Três Lagoas, Selvíria, Brasilândia,
                    Anaurilândia e Santa Rita do Pardo) e{" "}
                    <span className="font-semibold">Energisa MS</span> para os demais
                    municípios.
                  </p>
                )}

                {projection.diagnostics.estimatedConsumptionCount > 0 && (
                  <p>
                    <span className="font-semibold text-amber-800">
                      Consumo (kWh) ausente em{" "}
                      {formatNum(projection.diagnostics.estimatedConsumptionCount)}{" "}
                      faturas:
                    </span>{" "}
                    estimado dividindo o valor total da fatura pela tarifa média de
                    referência com ICMS de 17% (R$ 1,1887/kWh Energisa MS conforme{" "}
                    <em>calculadoraenergia.com.br</em> e R$ 1,0747/kWh Elektro) apenas
                    para fins de cálculo das bandeiras tarifárias.
                  </p>
                )}

                {projection.diagnostics.elektroBillCount === 0 && (
                  <p>
                    <span className="font-semibold text-amber-800">
                      Faturas Elektro não identificadas no recorte atual:
                    </span>{" "}
                    a coluna Elektro aparece zerada porque nenhuma fatura concluída do
                    filtro selecionado pertence à Neoenergia Elektro.
                  </p>
                )}

                <p>
                  <span className="font-semibold text-slate-800">
                    Bandeiras no Mercado Livre:
                  </span>{" "}
                  as faturas identificadas como Mercado Livre (ACL) são mantidas no
                  reajuste de distribuição/encargos da base, porém ficam{" "}
                  <span className="font-semibold">isentas do adicional de bandeira</span>{" "}
                  tarifária (que incide apenas sobre o consumo do Mercado Cativo).
                </p>
              </div>
            </div>

            {/* Bloco 2: Critérios, Raciocínio Regulatório e Fontes */}
            <div className="bg-white border border-slate-200 rounded-2xl p-6 space-y-4">
              <div className="flex items-center gap-2">
                <HelpCircle size={16} className="text-sanesul-primary shrink-0" />
                <h3 className="text-base font-bold text-slate-900">
                  Raciocínio das Premissas, Fontes e Itens Não Verificados
                </h3>
              </div>

              <div className="space-y-3 text-xs text-slate-600 leading-relaxed">
                <div>
                  <div className="font-bold text-slate-800 mb-1">
                    1. Energisa MS — Base de cálculo e premissa de +7,50% (Estimativa)
                  </div>
                  <p>
                    Segundo a fonte{" "}
                    <a
                      href="https://calculadoraenergia.com.br/tarifa/energisa-ms"
                      target="_blank"
                      rel="noopener noreferrer"
                      className="text-sanesul-primary font-semibold underline underline-offset-2"
                    >
                      calculadoraenergia.com.br/tarifa/energisa-ms
                    </a>{" "}
                    e a ANEEL (REH nº 3.582/2026), a tarifa B1 sem impostos vigente desde
                    24/04/2026 é de <strong>R$ 0,9866/kWh</strong> (TUSD R$ 0,662 + TE
                    R$ 0,325; ICMS MS de 17% &ldquo;por dentro&rdquo;), refletindo o
                    reajuste oficial de <strong>+12,11%</strong> em 2026 (+11,98% BT /
                    +12,39% AT). Como a última Revisão Tarifária Periódica ocorreu em
                    abril/2023 (+9,28%, ciclo de 5 anos até 2028),{" "}
                    <strong>abril/2027 será um Reajuste Tarifário Anual (RTA)</strong>. A
                    estimativa base de +7,50% parte do IPCA projetado para 2027 no
                    Boletim Focus de dez/2026 (<strong>5,32%</strong>) acrescido de
                    pressão estrutural de encargos setoriais (CDE) e da reversão parcial
                    do diferimento de ~R$ 21 milhões aplicado em abril/2026.
                  </p>
                </div>

                <div>
                  <div className="font-bold text-slate-800 mb-1">
                    2. Neoenergia Elektro — Base de cálculo e premissa de +6,80% (Estimativa)
                  </div>
                  <p>
                    Atende municípios do leste de MS com data-base anual em{" "}
                    <strong>27 de agosto</strong>. Em 27/08/2026 a ANEEL homologou
                    reajuste médio de <strong>+9,58%</strong> (+12,19% BT / +4,10% AT),
                    após +11,88% em agosto/2025 (REH nº 3.510/2025). Como a última
                    Revisão Tarifária Periódica ocorreu em agosto/2023 (-8,32%, ciclo de
                    4 anos 2024–2027),{" "}
                    <strong>
                      agosto/2027 será ano de Revisão Tarifária Periódica (RTP)
                    </strong>
                    , com recálculo da Base de Remuneração Regulatória e Fator X. O
                    cenário base adota estimativa prudente de +6,80% a partir de
                    setembro/2027 (efeito mensal cheio), com carregamento do reajuste
                    oficial de 2026 de janeiro a agosto.
                  </p>
                </div>

                <div>
                  <div className="font-bold text-slate-800 mb-1">
                    3. Bandeiras Tarifárias ANEEL (Valores oficiais / Acionamento estimado)
                  </div>
                  <p>
                    Valores oficiais vigentes sem tributos: Verde (R$ 0,00), Amarela
                    (R$ 0,01885/kWh), Vermelha P1 (R$ 0,04463/kWh) e Vermelha P2
                    (R$ 0,07877/kWh). O calendário de acionamento de 2027 é{" "}
                    <strong>estimativa</strong> baseada na sazonalidade hidrológica
                    (período úmido verde, transição amarela e pico seco vermelho P1).
                  </p>
                </div>

                <div className="pt-2 border-t border-slate-100">
                  <div className="font-bold text-amber-800 mb-1">
                    4. Informações Não Verificadas / Limitações Declaradas
                  </div>
                  <ul className="list-disc pl-4 space-y-1 text-slate-600">
                    <li>
                      <strong>Índices oficiais de 2027:</strong> inexistentes até a data
                      atual (serão definidos pela ANEEL em abril/2027 para Energisa MS e
                      agosto/2027 para Elektro).
                    </li>
                    <li>
                      <strong>Histórico de 2024 e nº da REH Elektro 2026:</strong> os
                      percentuais exatos dos reajustes ordinários de 2024 (Energisa MS e
                      Elektro) e o número da Resolução Homologatória de agosto/2026 da
                      Elektro não foram confirmados nas fontes consultadas.
                    </li>
                    <li>
                      <strong>Estrutura tarifária Grupo A vs. B:</strong> a tarifa
                      unitária exibida na{" "}
                      <em>calculadoraenergia.com.br/tarifa/energisa-ms</em> corresponde à
                      classe B1 convencional; para preservar a aderência às contas reais
                      da Sanesul (que incluem Grupo A, demanda e geração distribuída), os
                      percentuais são aplicados diretamente sobre a despesa histórica das
                      próprias faturas.
                    </li>
                  </ul>
                </div>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
