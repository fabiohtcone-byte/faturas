import React, { useState, useMemo } from "react";
import {
  TrendingUp,
  DollarSign,
  GitCompare,
  Sliders,
  CheckCircle2,
  FileSpreadsheet,
  Plus,
  Trash2,
  Building,
  Search,
  Filter,
  RotateCcw,
  Sparkles,
  Calculator,
  Table,
  ArrowUpRight,
  Award,
  Calendar,
} from "lucide-react";
import { BillData, UCLocinMapping } from "../types";

export type ConcessionariaType = "Energisa" | "Elektro";
export type GrupoTensaoType = "A3" | "A3a" | "A4";
export type TrafoCategoryType = "Até 112,5kVA" | "Acima de 112,5kVA";
export type BandeiraType =
  | "Verde"
  | "Amarela"
  | "Vermelha 1"
  | "Vermelha 2"
  | "Escassez Hídrica";

export interface SubgroupTariffRates {
  azulConsumoPta: number;
  azulConsumoFPta: number;
  azulDemandaPta: number;
  azulDemandaFPta: number;
  verdeConsumoPta: number;
  verdeConsumoFPta: number;
  verdeDemanda: number;
  convencionalConsumo: number;
  brancaConsumoPta: number;
  brancaConsumoIntermed: number;
  brancaConsumoFPta: number;
}

export interface SpreadsheetConfigParams {
  // Alíquotas embutidas nas tarifas homologadas (para desmembrar R$ S/ TRIB. (E) e R$ + TRIBUTOS (F) sem sobretaxar)
  icmsPercent: number; // 17%
  cofinsPercent: number; // 5%
  pisPercent: number; // 1%
  // Adicional de Bandeiras Tarifárias (R$/100kWh - já com impostos incluídos)
  bandeiraVerde100kWh: number; // 0
  bandeiraAmarela100kWh: number; // 1.874
  bandeiraVermelha1_100kWh: number; // 3.97
  bandeiraVermelha2_100kWh: number; // 9.49
  bandeiraEscassezHidrica100kWh: number; // 14.20
  // Tabelas Homologadas (Energisa e Elektro por Grupo de Tensão A3, A3a, A4 - já com impostos incluídos)
  tarifas: Record<ConcessionariaType, Record<GrupoTensaoType, SubgroupTariffRates>>;
}

const DEFAULT_SPREADSHEET_PARAMS: SpreadsheetConfigParams = {
  icmsPercent: 17.0,
  cofinsPercent: 5.0,
  pisPercent: 1.0,
  bandeiraVerde100kWh: 0.0,
  bandeiraAmarela100kWh: 1.874,
  bandeiraVermelha1_100kWh: 3.97,
  bandeiraVermelha2_100kWh: 9.49,
  bandeiraEscassezHidrica100kWh: 14.2,
  tarifas: {
    Energisa: {
      A3: {
        azulConsumoPta: 0.47541,
        azulConsumoFPta: 0.33103,
        azulDemandaPta: 58.28,
        azulDemandaFPta: 18.84,
        verdeConsumoPta: 2.22888,
        verdeConsumoFPta: 0.33103,
        verdeDemanda: 18.84,
        convencionalConsumo: 0.69365,
        brancaConsumoPta: 1.4307,
        brancaConsumoIntermed: 0.92644,
        brancaConsumoFPta: 0.56656,
      },
      A3a: {
        azulConsumoPta: 0.49535,
        azulConsumoFPta: 0.35097,
        azulDemandaPta: 71.5,
        azulDemandaFPta: 25.03,
        verdeConsumoPta: 2.22888,
        verdeConsumoFPta: 0.35097,
        verdeDemanda: 25.03,
        convencionalConsumo: 0.69365,
        brancaConsumoPta: 1.4307,
        brancaConsumoIntermed: 0.92644,
        brancaConsumoFPta: 0.56656,
      },
      A4: {
        azulConsumoPta: 0.49535,
        azulConsumoFPta: 0.35097,
        azulDemandaPta: 71.5,
        azulDemandaFPta: 25.03,
        verdeConsumoPta: 2.22888,
        verdeConsumoFPta: 0.35097,
        verdeDemanda: 25.03,
        convencionalConsumo: 0.69365,
        brancaConsumoPta: 1.4307,
        brancaConsumoIntermed: 0.92644,
        brancaConsumoFPta: 0.56656,
      },
    },
    Elektro: {
      A3: {
        azulConsumoPta: 0.50674,
        azulConsumoFPta: 0.34111,
        azulDemandaPta: 25.8,
        azulDemandaFPta: 11.98,
        verdeConsumoPta: 1.70179,
        verdeConsumoFPta: 0.34111,
        verdeDemanda: 11.98,
        convencionalConsumo: 0.53505,
        brancaConsumoPta: 1.12162,
        brancaConsumoIntermed: 0.72339,
        brancaConsumoFPta: 0.47213,
      },
      A3a: {
        azulConsumoPta: 0.4647,
        azulConsumoFPta: 0.31774,
        azulDemandaPta: 50.84,
        azulDemandaFPta: 21.61,
        verdeConsumoPta: 1.70179,
        verdeConsumoFPta: 0.31774,
        verdeDemanda: 21.61,
        convencionalConsumo: 0.53505,
        brancaConsumoPta: 1.12162,
        brancaConsumoIntermed: 0.72339,
        brancaConsumoFPta: 0.47213,
      },
      A4: {
        azulConsumoPta: 0.4647,
        azulConsumoFPta: 0.31774,
        azulDemandaPta: 50.84,
        azulDemandaFPta: 21.61,
        verdeConsumoPta: 1.70179,
        verdeConsumoFPta: 0.31774,
        verdeDemanda: 21.61,
        convencionalConsumo: 0.53505,
        brancaConsumoPta: 1.12162,
        brancaConsumoIntermed: 0.72339,
        brancaConsumoFPta: 0.47213,
      },
    },
  },
};

export interface CalculatorInputs {
  ucReferencia: string;
  referenciaMesKey: string; // "MEDIA_12M" ou chave cronológica ex: "202603"
  referenciaMesLabel: string; // Ex: "Média Histórica" ou "MARÇO/2026"
  concessionaria: ConcessionariaType;
  trafo: TrafoCategoryType;
  demandaContratadaPonta: number;
  demandaContratadaForaPonta: number;
  grupoTensao: GrupoTensaoType;
  bandeira: BandeiraType;
  consumoPonta: number;
  consumoIntermediario: number;
  consumoForaPonta: number;
  demandaMedidaPonta: number;
  demandaMedidaForaPonta: number;
  valorFaturaReal?: number;
  modalidadeNaFatura?: string;
}

const DEFAULT_CALCULATOR_INPUTS: CalculatorInputs = {
  ucReferencia: "EXEMPLO_PLANILHA",
  referenciaMesKey: "EXEMPLO",
  referenciaMesLabel: "Exemplo Oficial da Planilha",
  concessionaria: "Energisa",
  trafo: "Até 112,5kVA",
  demandaContratadaPonta: 30,
  demandaContratadaForaPonta: 30,
  grupoTensao: "A4",
  bandeira: "Escassez Hídrica",
  consumoPonta: 0,
  consumoIntermediario: 0,
  consumoForaPonta: 4316.0,
  demandaMedidaPonta: 0.04,
  demandaMedidaForaPonta: 20.22,
};

export interface MigracaoEfetivada {
  id: string;
  uc: string;
  cidade: string;
  gerencia: string;
  modalidadeAnterior: string;
  modalidadeNova: string;
  dataMudanca: string;
  demandaAnterior: string;
  demandaNova: string;
  economiaEstimadaMes: number;
  economiaRealizada12m: number;
  status: "Em Análise" | "Protocolada" | "Implantada" | "Concluída";
  observacoes?: string;
}

interface SimulacaoModalidadeProps {
  bills: BillData[];
  ucMappings: UCLocinMapping[];
  getCidade: (uc: string, fallback?: string) => string;
  getGerencia: (uc: string) => string;
  getLocin: (uc: string) => string;
  getEndereco: (uc: string, fallback?: string) => string;
}

const parseNum = (val: any): number => {
  if (val === undefined || val === null || val === "") return 0;
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  const s = String(val).trim().replace(/\./g, "").replace(",", ".");
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
};

const formatMoeda = (val: number): string =>
  val.toLocaleString("pt-BR", { style: "currency", currency: "BRL" });

const formatNum = (val: number, decimals = 2): string =>
  val.toLocaleString("pt-BR", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });

const MONTH_MAP: Record<string, number> = {
  janeiro: 1,
  jan: 1,
  "01": 1,
  fevereiro: 2,
  fev: 2,
  "02": 2,
  marco: 3,
  março: 3,
  mar: 3,
  "03": 3,
  abril: 4,
  abr: 4,
  "04": 4,
  maio: 5,
  mai: 5,
  "05": 5,
  junho: 6,
  jun: 6,
  "06": 6,
  julho: 7,
  jul: 7,
  "07": 7,
  agosto: 8,
  ago: 8,
  "08": 8,
  setembro: 9,
  set: 9,
  "09": 9,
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

const MONTH_NAMES_PT: Record<number, string> = {
  1: "JANEIRO",
  2: "FEVEREIRO",
  3: "MARÇO",
  4: "ABRIL",
  5: "MAIO",
  6: "JUNHO",
  7: "JULHO",
  8: "AGOSTO",
  9: "SETEMBRO",
  10: "OUTUBRO",
  11: "NOVEMBRO",
  12: "DEZEMBRO",
};

const getBillChronologicalParts = (
  b: BillData,
): { key: number; month: number; year: number; label: string } => {
  const rawMes = String(b.mesReferencia || "")
    .toLowerCase()
    .trim();
  let year = parseInt(String(b.anoLeitura || "0"), 10);
  let month = 0;

  const slashParts = rawMes.split("/");
  if (slashParts.length === 2) {
    const mPart = slashParts[0].trim();
    const yPart = parseInt(slashParts[1].trim(), 10);
    if (!isNaN(yPart)) {
      year = yPart < 100 ? 2000 + yPart : yPart;
    }
    month = MONTH_MAP[mPart] || parseInt(mPart, 10) || 0;
  } else {
    month = MONTH_MAP[rawMes] || parseInt(rawMes, 10) || 0;
  }

  if (!year || isNaN(year)) {
    year = month >= 10 ? 2025 : 2026;
  }

  const key = year * 100 + month;
  const monthName = MONTH_NAMES_PT[month] || String(b.mesReferencia || "MÊS").toUpperCase();
  const label = month > 0 ? `${monthName}/${year}` : `${monthName}`;

  return { key, month, year, label };
};

const getBillChronologicalKey = (b: BillData): number =>
  getBillChronologicalParts(b).key;

/**
 * Motor matemático da planilha:
 * - Todas as tarifas informadas (Coluna C) já possuem impostos incluídos!
 * - Portanto, R$ + TRIBUTOS (Coluna F) = LEITURAS (D) × TARIFAS (C) diretamente (sem sobretaxação).
 * - R$ S/ TRIB. (Coluna E) = R$ + TRIBUTOS (F) × (1 - Alíquota de Tributos), apenas desmembrando o valor líquido sem imposto.
 * - Sem Subvenção, sem Fat.Pot. e sem Custo de Migração.
 */
function calculateSpreadsheetSimulation(
  inputs: CalculatorInputs,
  config: SpreadsheetConfigParams,
) {
  const somaImpostosPercent =
    (config.icmsPercent || 17) + (config.cofinsPercent || 5) + (config.pisPercent || 1);
  const fatorSemTributos = Math.max(0.01, 1 - somaImpostosPercent / 100);

  // 1. Tarifas base da Concessionária e Grupo de Tensão (já com impostos incluídos, sem subvenção)
  const baseRates =
    config.tarifas[inputs.concessionaria]?.[inputs.grupoTensao] ||
    config.tarifas.Energisa.A4;

  const tAzulConsPta = baseRates.azulConsumoPta;
  const tAzulConsFPta = baseRates.azulConsumoFPta;
  const tAzulDemPta = baseRates.azulDemandaPta;
  const tAzulDemFPta = baseRates.azulDemandaFPta;

  const tVerdeConsPta = baseRates.verdeConsumoPta;
  const tVerdeConsFPta = baseRates.verdeConsumoFPta;
  const tVerdeDem = baseRates.verdeDemanda;

  const tConvCons = baseRates.convencionalConsumo;

  const tBrancaConsPta = baseRates.brancaConsumoPta;
  const tBrancaConsIntermed = baseRates.brancaConsumoIntermed;
  const tBrancaConsFPta = baseRates.brancaConsumoFPta;

  // 2. Tarifa de Bandeira Tarifária (R$/kWh = valor de R$/100kWh dividido por 100, já com imposto incluído)
  let tarifaBandeiraKwh = 0;
  if (inputs.bandeira === "Amarela") {
    tarifaBandeiraKwh = config.bandeiraAmarela100kWh / 100;
  } else if (inputs.bandeira === "Vermelha 1") {
    tarifaBandeiraKwh = config.bandeiraVermelha1_100kWh / 100;
  } else if (inputs.bandeira === "Vermelha 2") {
    tarifaBandeiraKwh = config.bandeiraVermelha2_100kWh / 100;
  } else if (inputs.bandeira === "Escassez Hídrica") {
    tarifaBandeiraKwh = config.bandeiraEscassezHidrica100kWh / 100;
  }

  // 3. Leituras de Consumo e Demanda
  const consPta = Math.max(0, inputs.consumoPonta);
  const consIntermed = Math.max(0, inputs.consumoIntermediario);
  const consFPta = Math.max(0, inputs.consumoForaPonta);
  const consTotal = consPta + consIntermed + consFPta;

  const demContrPta = Math.max(0, inputs.demandaContratadaPonta);
  const demContrFPta = Math.max(0, inputs.demandaContratadaForaPonta);
  const demMedPta = Math.max(0, inputs.demandaMedidaPonta);
  const demMedFPta = Math.max(0, inputs.demandaMedidaForaPonta);

  // Limites de Ultrapassagem (5% acima da Demanda Contratada)
  const limiteUltrapPta = demContrPta * 1.05;
  const limiteUltrapFPta = demContrFPta * 1.05;

  // Demanda Faturável em cada modalidade (respeita Demanda Contratada informada)
  const leituraDemAzulPta =
    demContrPta > 0 ? demContrPta : demMedPta > 0 ? Math.max(30, demMedPta) : 0;
  const leituraDemAzulFPta =
    demContrFPta > 0 ? demContrFPta : Math.max(30, demMedFPta);
  const leituraDemVerde =
    demContrFPta > 0 ? demContrFPta : Math.max(30, demMedFPta, demMedPta);

  // Parcela Adicional de Bandeira
  const rsBandComTrib = consTotal * tarifaBandeiraKwh;
  const rsBandSemTrib = rsBandComTrib * fatorSemTributos;

  // --- BLOCO B26:F34 — TARIFA HORÁRIA AZUL ---
  const azulConsPtaComTrib = consPta * tAzulConsPta;
  const azulConsPtaSemTrib = azulConsPtaComTrib * fatorSemTributos;

  const azulConsFPtaComTrib = consFPta * tAzulConsFPta;
  const azulConsFPtaSemTrib = azulConsFPtaComTrib * fatorSemTributos;

  const azulDemPtaComTrib = leituraDemAzulPta * tAzulDemPta;
  const azulDemPtaSemTrib = azulDemPtaComTrib * fatorSemTributos;

  const azulDemFPtaComTrib = leituraDemAzulFPta * tAzulDemFPta;
  const azulDemFPtaSemTrib = azulDemFPtaComTrib * fatorSemTributos;

  const totalAzul =
    azulConsPtaComTrib +
    azulConsFPtaComTrib +
    azulDemPtaComTrib +
    azulDemFPtaComTrib +
    rsBandComTrib;

  // --- BLOCO B35:F42 — TARIFA HORÁRIA VERDE ---
  const verdeConsPtaComTrib = consPta * tVerdeConsPta;
  const verdeConsPtaSemTrib = verdeConsPtaComTrib * fatorSemTributos;

  const verdeConsFPtaComTrib = consFPta * tVerdeConsFPta;
  const verdeConsFPtaSemTrib = verdeConsFPtaComTrib * fatorSemTributos;

  const verdeDemComTrib = leituraDemVerde * tVerdeDem;
  const verdeDemSemTrib = verdeDemComTrib * fatorSemTributos;

  const totalVerde =
    verdeConsPtaComTrib + verdeConsFPtaComTrib + verdeDemComTrib + rsBandComTrib;

  // --- BLOCO B43:F47 — TARIFA CONVENCIONAL (Optante B) ---
  const convConsComTrib = consTotal * tConvCons;
  const convConsSemTrib = convConsComTrib * fatorSemTributos;

  const totalConv = convConsComTrib + rsBandComTrib;

  // --- BLOCO B48:F54 — TARIFA BRANCA (Optante B Horo-Sazonal) ---
  const brancaConsPtaComTrib = consPta * tBrancaConsPta;
  const brancaConsPtaSemTrib = brancaConsPtaComTrib * fatorSemTributos;

  const brancaConsIntermedComTrib = consIntermed * tBrancaConsIntermed;
  const brancaConsIntermedSemTrib = brancaConsIntermedComTrib * fatorSemTributos;

  const brancaConsFPtaComTrib = consFPta * tBrancaConsFPta;
  const brancaConsFPtaSemTrib = brancaConsFPtaComTrib * fatorSemTributos;

  const totalBranca =
    brancaConsPtaComTrib +
    brancaConsIntermedComTrib +
    brancaConsFPtaComTrib +
    rsBandComTrib;

  // Ranking das Opções Tarifárias
  const elegivelGrupoB = inputs.trafo === "Até 112,5kVA";

  const opcoesTodas = [
    {
      id: "VERDE" as const,
      label: "TARIFA HORÁRIA VERDE",
      valorTotal: totalVerde,
      elegivel: true,
      badgeClass: "bg-emerald-50 text-emerald-700 border-emerald-300",
      solidBtnClass: "bg-[#008a52] text-white",
      cardTheme: {
        bg: "bg-emerald-50/70",
        border: "border-emerald-200",
        titleText: "text-emerald-950",
        subText: "text-emerald-800",
        iconText: "text-emerald-700",
        divider: "border-emerald-200/80",
      },
    },
    {
      id: "BRANCA" as const,
      label: "TARIFA BRANCA",
      valorTotal: totalBranca,
      elegivel: elegivelGrupoB,
      badgeClass: "bg-purple-50 text-purple-700 border-purple-300",
      solidBtnClass: "bg-[#7014f2] text-white",
      cardTheme: {
        bg: "bg-[#f5f3ff]",
        border: "border-purple-200",
        titleText: "text-[#2e1065]",
        subText: "text-[#4c1d95]",
        iconText: "text-purple-700",
        divider: "border-purple-200/80",
      },
    },
    {
      id: "CONVENCIONAL" as const,
      label: "TARIFA CONVENCIONAL",
      valorTotal: totalConv,
      elegivel: elegivelGrupoB,
      badgeClass: "bg-amber-50 text-amber-700 border-amber-300",
      solidBtnClass: "bg-[#f59200] text-white",
      cardTheme: {
        bg: "bg-amber-50/70",
        border: "border-amber-200",
        titleText: "text-amber-950",
        subText: "text-amber-800",
        iconText: "text-amber-700",
        divider: "border-amber-200/80",
      },
    },
    {
      id: "AZUL" as const,
      label: "TARIFA HORÁRIA AZUL",
      valorTotal: totalAzul,
      elegivel: true,
      badgeClass: "bg-sky-50 text-sky-700 border-sky-300",
      solidBtnClass: "bg-[#0077c8] text-white",
      cardTheme: {
        bg: "bg-sky-50/70",
        border: "border-sky-200",
        titleText: "text-sky-950",
        subText: "text-sky-800",
        iconText: "text-sky-700",
        divider: "border-sky-200/80",
      },
    },
  ];

  const opcoesElegiveis = opcoesTodas
    .filter((o) => o.elegivel)
    .sort((a, b) => a.valorTotal - b.valorTotal);

  const melhorOpcao = opcoesElegiveis[0] || opcoesTodas[0];

  // Ordena todas as 4 opções pelo menor valor (1º, 2º, 3º, 4º)
  const rankingQuad = [...opcoesTodas]
    .sort((a, b) => a.valorTotal - b.valorTotal)
    .map((op) => ({
      ...op,
      diferencaMelhor: op.valorTotal - melhorOpcao.valorTotal,
    }));

  // Índices H21 e I21 do card de Melhor Opção
  const opcaoComparada = rankingQuad[2] || rankingQuad[1] || rankingQuad[0];
  const razaoH21 =
    opcaoComparada && opcaoComparada.valorTotal > 0
      ? melhorOpcao.valorTotal / opcaoComparada.valorTotal
      : 1;
  const economiaPercentI21 = Math.max(0, (1 - razaoH21) * 100);

  return {
    somaImpostosPercent,
    fatorSemTributos,
    tarifaBandeiraKwh,
    consPta,
    consIntermed,
    consFPta,
    consTotal,
    leituraDemAzulPta,
    leituraDemAzulFPta,
    leituraDemVerde,
    limiteUltrapPta,
    limiteUltrapFPta,
    linhasAzul: {
      consPta: {
        tarifa: tAzulConsPta,
        leitura: consPta,
        semTrib: azulConsPtaSemTrib,
        rs: azulConsPtaComTrib,
      },
      consFPta: {
        tarifa: tAzulConsFPta,
        leitura: consFPta,
        semTrib: azulConsFPtaSemTrib,
        rs: azulConsFPtaComTrib,
      },
      demPta: {
        tarifa: tAzulDemPta,
        leitura: leituraDemAzulPta,
        semTrib: azulDemPtaSemTrib,
        rs: azulDemPtaComTrib,
      },
      demFPta: {
        tarifa: tAzulDemFPta,
        leitura: leituraDemAzulFPta,
        semTrib: azulDemFPtaSemTrib,
        rs: azulDemFPtaComTrib,
      },
      bandeira: {
        tarifa: tarifaBandeiraKwh,
        leitura: consTotal,
        semTrib: rsBandSemTrib,
        rs: rsBandComTrib,
      },
      total: totalAzul,
    },
    linhasVerde: {
      consPta: {
        tarifa: tVerdeConsPta,
        leitura: consPta,
        semTrib: verdeConsPtaSemTrib,
        rs: verdeConsPtaComTrib,
      },
      consFPta: {
        tarifa: tVerdeConsFPta,
        leitura: consFPta,
        semTrib: verdeConsFPtaSemTrib,
        rs: verdeConsFPtaComTrib,
      },
      dem: {
        tarifa: tVerdeDem,
        leitura: leituraDemVerde,
        semTrib: verdeDemSemTrib,
        rs: verdeDemComTrib,
      },
      bandeira: {
        tarifa: tarifaBandeiraKwh,
        leitura: consTotal,
        semTrib: rsBandSemTrib,
        rs: rsBandComTrib,
      },
      total: totalVerde,
    },
    linhasConvencional: {
      cons: {
        tarifa: tConvCons,
        leitura: consTotal,
        semTrib: convConsSemTrib,
        rs: convConsComTrib,
      },
      bandeira: {
        tarifa: tarifaBandeiraKwh,
        leitura: consTotal,
        semTrib: rsBandSemTrib,
        rs: rsBandComTrib,
      },
      total: totalConv,
    },
    linhasBranca: {
      consPta: {
        tarifa: tBrancaConsPta,
        leitura: consPta,
        semTrib: brancaConsPtaSemTrib,
        rs: brancaConsPtaComTrib,
      },
      consIntermed: {
        tarifa: tBrancaConsIntermed,
        leitura: consIntermed,
        semTrib: brancaConsIntermedSemTrib,
        rs: brancaConsIntermedComTrib,
      },
      consFPta: {
        tarifa: tBrancaConsFPta,
        leitura: consFPta,
        semTrib: brancaConsFPtaSemTrib,
        rs: brancaConsFPtaComTrib,
      },
      bandeira: {
        tarifa: tarifaBandeiraKwh,
        leitura: consTotal,
        semTrib: rsBandSemTrib,
        rs: rsBandComTrib,
      },
      total: totalBranca,
    },
    melhorOpcao,
    rankingQuad,
    opcoesTodas,
    razaoH21,
    economiaPercentI21,
  };
}

export interface UcMonthEntry {
  keyStr: string;
  keyNum: number;
  label: string;
  bill: BillData;
  inputs: CalculatorInputs;
}

export const SimulacaoModalidadeTarifaria: React.FC<SimulacaoModalidadeProps> = ({
  bills,
  getCidade,
  getGerencia,
  getLocin,
  getEndereco,
}) => {
  // 1. Parâmetros da Planilha (Tarifas Energisa/Elektro e Bandeiras)
  const [sheetParams, setSheetParams] = useState<SpreadsheetConfigParams>(() => {
    try {
      const saved = localStorage.getItem("sanesul_tarifa_planilha_params_v6");
      if (saved) {
        const parsed = JSON.parse(saved);
        return {
          ...DEFAULT_SPREADSHEET_PARAMS,
          ...parsed,
          tarifas: {
            Energisa: {
              ...DEFAULT_SPREADSHEET_PARAMS.tarifas.Energisa,
              ...(parsed.tarifas?.Energisa || {}),
            },
            Elektro: {
              ...DEFAULT_SPREADSHEET_PARAMS.tarifas.Elektro,
              ...(parsed.tarifas?.Elektro || {}),
            },
          },
        };
      }
    } catch {}
    return DEFAULT_SPREADSHEET_PARAMS;
  });

  // 2. Estado da Calculadora Individual
  const [calcInputs, setCalcInputs] = useState<CalculatorInputs>(
    DEFAULT_CALCULATOR_INPUTS,
  );

  // Busca por número da UC na Calculadora (Aba 1)
  const [calcUcSearch, setCalcUcSearch] = useState("");

  // Overrides de Trafo por UC (Até 112,5kVA vs Acima de 112,5kVA)
  const [ucTrafoOverrides, setUcTrafoOverrides] = useState<
    Record<string, TrafoCategoryType>
  >(() => {
    try {
      const saved = localStorage.getItem("sanesul_uc_trafo_overrides");
      if (saved) return JSON.parse(saved);
    } catch {}
    return {};
  });

  const handleToggleUcTrafo = (uc: string, current: TrafoCategoryType) => {
    const next: TrafoCategoryType =
      current === "Até 112,5kVA" ? "Acima de 112,5kVA" : "Até 112,5kVA";
    setUcTrafoOverrides((prev) => {
      const updated = { ...prev, [uc]: next };
      try {
        localStorage.setItem("sanesul_uc_trafo_overrides", JSON.stringify(updated));
      } catch {}
      return updated;
    });
  };

  // 3. Histórico de Migrações Efetivadas
  const [migracoes, setMigracoes] = useState<MigracaoEfetivada[]>(() => {
    try {
      const saved = localStorage.getItem("sanesul_modalidade_migracoes");
      if (saved) return JSON.parse(saved);
    } catch {}
    return [];
  });

  const [isNewMigracaoModalOpen, setIsNewMigracaoModalOpen] = useState(false);
  const [editingMigracao, setEditingMigracao] = useState<Partial<MigracaoEfetivada>>({
    uc: "",
    modalidadeAnterior: "AZUL",
    modalidadeNova: "VERDE",
    dataMudanca: new Date().toISOString().slice(0, 7),
    status: "Implantada",
    economiaEstimadaMes: 0,
    economiaRealizada12m: 0,
  });

  // 4. Navegação e Filtros
  const [selectedSubTab, setSelectedSubTab] = useState<
    "calculadora_planilha" | "simulador_lote" | "tabelas_impostos" | "migracoes_efetivadas"
  >("calculadora_planilha");

  const [searchTerm, setSearchTerm] = useState("");
  const [selectedGerencia, setSelectedGerencia] = useState("TODAS");
  const [selectedRecomendacao, setSelectedRecomendacao] = useState<string>("TODAS");
  const [selectedReferenciaLote, setSelectedReferenciaLote] =
    useState<string>("MEDIA_12M");
  const [globalBandeiraLote, setGlobalBandeiraLote] =
    useState<BandeiraType>("Escassez Hídrica");
  const [incluirOptanteGrupoBLote, setIncluirOptanteGrupoBLote] =
    useState<boolean>(true);

  const handleSaveSheetParams = (newParams: SpreadsheetConfigParams) => {
    setSheetParams(newParams);
    try {
      localStorage.setItem(
        "sanesul_tarifa_planilha_params_v6",
        JSON.stringify(newParams),
      );
    } catch {}
  };

  // Resultado em tempo real da Calculadora da Planilha
  const calcResult = useMemo(
    () => calculateSpreadsheetSimulation(calcInputs, sheetParams),
    [calcInputs, sheetParams],
  );

  // Lista de todas as referências (Mês/Ano) existentes nas faturas importadas
  const todasReferenciasDisponiveis = useMemo(() => {
    const map = new Map<string, { keyStr: string; keyNum: number; label: string }>();
    bills.forEach((b) => {
      if (b.status !== "completed" || !b.uc) return;
      const parts = getBillChronologicalParts(b);
      if (parts.key > 0) {
        const keyStr = String(parts.key);
        if (!map.has(keyStr)) {
          map.set(keyStr, { keyStr, keyNum: parts.key, label: parts.label });
        }
      }
    });
    return Array.from(map.values()).sort((a, b) => b.keyNum - a.keyNum);
  }, [bills]);

  // 5. Cálculo em Lote e Mapeamento de Referências Mensais por UC (Sem Custo de Migração)
  const simulacoesLote = useMemo(() => {
    const completedBills = bills.filter((b) => b.status === "completed" && b.uc);

    const ucBillsMap = new Map<string, BillData[]>();
    completedBills.forEach((b) => {
      const uc = String(b.uc).trim();
      if (!ucBillsMap.has(uc)) ucBillsMap.set(uc, []);
      ucBillsMap.get(uc)!.push(b);
    });

    const list: any[] = [];

    ucBillsMap.forEach((uBills, uc) => {
      const sortedBills = [...uBills].sort(
        (a, b) => getBillChronologicalKey(a) - getBillChronologicalKey(b),
      );

      const uniqueMonthBillsMap = new Map<number, BillData>();
      sortedBills.forEach((b) => {
        uniqueMonthBillsMap.set(getBillChronologicalKey(b), b);
      });
      const deduplicatedBills = Array.from(uniqueMonthBillsMap.entries())
        .sort((a, b) => a[0] - b[0])
        .map((entry) => entry[1]);

      const last12 = deduplicatedBills.slice(-12);
      if (last12.length === 0) return;

      const lastBill = last12[last12.length - 1];
      const rawMod = (lastBill.modalidadeTarifaria || "").toUpperCase();
      const isVerde = rawMod.includes("VERDE");
      const isAzul = rawMod.includes("AZUL");
      const isBranca = rawMod.includes("BRANCA");
      const isConv = rawMod.includes("CONVENCIONAL");

      const hasDemand = last12.some(
        (b) =>
          parseNum(b.demandaForaPontaKW) > 0 ||
          parseNum(b.demandaPontaKW) > 0 ||
          parseNum(b.demandaPotenciaMedidaForaPonta) > 0 ||
          parseNum(b.demandaPotenciaMedidaPonta) > 0,
      );

      if (!isVerde && !isAzul && !hasDemand) return;

      const modalidadeAtual: "VERDE" | "AZUL" | "CONVENCIONAL" | "BRANCA" = isVerde
        ? "VERDE"
        : isAzul
          ? "AZUL"
          : isBranca
            ? "BRANCA"
            : isConv
              ? "CONVENCIONAL"
              : "AZUL";

      // Detecta Concessionária (Energisa ou Elektro)
      const rawConc = (lastBill.concessionaria || "").toUpperCase();
      const cidadeUc = getCidade(uc, lastBill.cidade).toUpperCase();
      const isElektro =
        rawConc.includes("ELEKTRO") ||
        rawConc.includes("NEOENERGIA") ||
        cidadeUc.includes("TRES LAGOAS") ||
        cidadeUc.includes("TRÊS LAGOAS") ||
        cidadeUc.includes("PARANAIBA") ||
        cidadeUc.includes("PARANAÍBA") ||
        cidadeUc.includes("APARECIDA DO TABOADO") ||
        cidadeUc.includes("CASSILANDIA") ||
        cidadeUc.includes("CASSILÂNDIA");
      const concessionaria: ConcessionariaType = isElektro ? "Elektro" : "Energisa";

      // Detecta Grupo de Tensão (A3, A3a, A4)
      const rawSub = (lastBill.subgrupo || "A4").toUpperCase();
      const grupoTensao: GrupoTensaoType = rawSub.includes("A3A")
        ? "A3a"
        : rawSub.includes("A3")
          ? "A3"
          : "A4";

      // Médias de Consumo e Demandas Medidas
      let sumConsP = 0;
      let sumConsIntermed = 0;
      let sumConsFP = 0;
      let maxDmp = 0;
      let maxDmfp = 0;
      let sumDemMedP = 0;
      let sumDemMedFP = 0;
      let sumValorTotal = 0;
      let count = 0;

      last12.forEach((b) => {
        const cp = parseNum(b.consumoKwhPonta);
        const cint = parseNum(b.consumoKwhIntermediaria);
        const cfp = parseNum(b.consumoKwhForaPonta) || parseNum(b.consumoGrupoB);
        const dmp = parseNum(b.demandaPotenciaMedidaPonta);
        const dmfp = parseNum(b.demandaPotenciaMedidaForaPonta);
        const vt = parseNum(b.valorTotal);

        sumConsP += cp;
        sumConsIntermed += cint;
        sumConsFP += cfp;
        sumDemMedP += dmp;
        sumDemMedFP += dmfp;
        sumValorTotal += vt;
        if (dmp > maxDmp) maxDmp = dmp;
        if (dmfp > maxDmfp) maxDmfp = dmfp;
        count++;
      });

      if (count === 0) return;

      const mediaConsP = sumConsP / count;
      const mediaConsIntermed = sumConsIntermed / count;
      const mediaConsFP = sumConsFP / count;
      const mediaDemMedP = sumDemMedP / count;
      const mediaDemMedFP = sumDemMedFP / count;
      const mediaValorFatura = sumValorTotal / count;

      const dcpAtual = isVerde ? 0 : Math.max(30, parseNum(lastBill.demandaPontaKW) || 30);
      const dcfpAtual = Math.max(
        30,
        parseNum(lastBill.demandaForaPontaKW) ||
          parseNum(lastBill.demandaTodosPeriodosKW) ||
          30,
      );

      // Regra de Transformador até 112,5 kVA
      const maxDemandaGeral = Math.max(dcpAtual, dcfpAtual, maxDmp, maxDmfp);
      const defaultTrafo: TrafoCategoryType =
        incluirOptanteGrupoBLote && maxDemandaGeral <= 95
          ? "Até 112,5kVA"
          : "Acima de 112,5kVA";
      const trafo: TrafoCategoryType = ucTrafoOverrides[uc] || defaultTrafo;

      // Constrói entradas individuais para cada mês de referência disponível nesta UC
      const monthsEntries: UcMonthEntry[] = deduplicatedBills
        .map((b) => {
          const parts = getBillChronologicalParts(b);
          const bMod = (b.modalidadeTarifaria || modalidadeAtual).toUpperCase();
          const bIsVerde = bMod.includes("VERDE");
          const bDcp = bIsVerde
            ? 0
            : parseNum(b.demandaPontaKW) || dcpAtual;
          const bDcfp =
            parseNum(b.demandaForaPontaKW) ||
            parseNum(b.demandaTodosPeriodosKW) ||
            dcfpAtual;
          const bDmp = parseNum(b.demandaPotenciaMedidaPonta);
          const bDmfp = parseNum(b.demandaPotenciaMedidaForaPonta);

          const monthInputs: CalculatorInputs = {
            ucReferencia: uc,
            referenciaMesKey: String(parts.key),
            referenciaMesLabel: parts.label,
            concessionaria,
            trafo,
            demandaContratadaPonta: bDcp === 0 ? (bDmp > 0 ? Math.max(30, Math.ceil(bDmp)) : 0) : bDcp,
            demandaContratadaForaPonta: Math.max(30, bDcfp || 30),
            grupoTensao,
            bandeira: globalBandeiraLote,
            consumoPonta: parseNum(b.consumoKwhPonta),
            consumoIntermediario: parseNum(b.consumoKwhIntermediaria),
            consumoForaPonta:
              parseNum(b.consumoKwhForaPonta) || parseNum(b.consumoGrupoB),
            demandaMedidaPonta: bDmp,
            demandaMedidaForaPonta: bDmfp,
            valorFaturaReal: parseNum(b.valorTotal),
            modalidadeNaFatura: b.modalidadeTarifaria || modalidadeAtual,
          };

          return {
            keyStr: String(parts.key),
            keyNum: parts.key,
            label: parts.label,
            bill: b,
            inputs: monthInputs,
          };
        })
        .sort((a, b) => b.keyNum - a.keyNum);

      // Entrada de Média Histórica dos Últimos 12 Meses (12m)
      const mediaCalcInputs: CalculatorInputs = {
        ucReferencia: uc,
        referenciaMesKey: "MEDIA_12M",
        referenciaMesLabel: `Média Últimos 12 Meses (${count} ${count === 1 ? "mês" : "meses"})`,
        concessionaria,
        trafo,
        demandaContratadaPonta:
          dcpAtual === 0 ? (maxDmp > 0 ? Math.max(30, Math.ceil(maxDmp)) : 0) : dcpAtual,
        demandaContratadaForaPonta: dcfpAtual,
        grupoTensao,
        bandeira: globalBandeiraLote,
        consumoPonta: mediaConsP,
        consumoIntermediario: mediaConsIntermed,
        consumoForaPonta: mediaConsFP,
        demandaMedidaPonta: mediaDemMedP || maxDmp,
        demandaMedidaForaPonta: mediaDemMedFP || maxDmfp,
        valorFaturaReal: mediaValorFatura,
        modalidadeNaFatura: modalidadeAtual,
      };

      // Define qual referência usar no Lote (Média, Última Fatura ou Mês Específico)
      let activeCalcInputs: CalculatorInputs | null = mediaCalcInputs;
      if (selectedReferenciaLote === "ULTIMA_FATURA") {
        activeCalcInputs = monthsEntries[0]?.inputs || mediaCalcInputs;
      } else if (selectedReferenciaLote !== "MEDIA_12M") {
        const foundRef = monthsEntries.find(
          (m) => m.keyStr === selectedReferenciaLote,
        );
        activeCalcInputs = foundRef ? foundRef.inputs : null;
      }

      if (!activeCalcInputs) return;

      const sim = calculateSpreadsheetSimulation(activeCalcInputs, sheetParams);

      // Custo na modalidade atual vs Melhor Opção (sem custo de migração)
      const opcaoAtualObj =
        sim.opcoesTodas.find((o) => o.id === modalidadeAtual) || sim.opcoesTodas[0];
      const custoAtualPlanilha = opcaoAtualObj.valorTotal;

      const melhorOpcao = sim.melhorOpcao;
      const custoMelhorOpcao = melhorOpcao.valorTotal;
      const economiaMensal = Math.max(0, custoAtualPlanilha - custoMelhorOpcao);
      const economiaAnual = economiaMensal * 12;

      const viavelMigrar =
        melhorOpcao.id !== modalidadeAtual && economiaMensal > 0;

      list.push({
        uc,
        cidade: getCidade(uc, lastBill.cidade),
        gerencia: getGerencia(uc) || lastBill.gerencia || "GERAL",
        locin: getLocin(uc) || lastBill.locin || "",
        endereco: getEndereco(uc, lastBill.endereco),
        concessionaria,
        grupoTensao,
        trafo,
        modalidadeAtual,
        dcpAtual,
        dcfpAtual,
        mediaConsP,
        mediaConsFP,
        consTotal: sim.consTotal,
        maxDmp,
        maxDmfp,
        custoVerde: sim.linhasVerde.total,
        custoAzul: sim.linhasAzul.total,
        custoConvencional: sim.linhasConvencional.total,
        custoBranca: sim.linhasBranca.total,
        custoAtualPlanilha,
        melhorModalidade: melhorOpcao.id,
        melhorModalidadeLabel: melhorOpcao.label,
        custoMelhorOpcao,
        economiaMensal,
        economiaAnual,
        viavelMigrar,
        recomendacao: viavelMigrar ? `MIGRAR_${melhorOpcao.id}` : "MANTER",
        ucCalcInputs: activeCalcInputs,
        mediaCalcInputs,
        monthsEntries,
      });
    });

    return list.sort((a, b) => b.economiaMensal - a.economiaMensal);
  }, [
    bills,
    sheetParams,
    ucTrafoOverrides,
    globalBandeiraLote,
    incluirOptanteGrupoBLote,
    selectedReferenciaLote,
    getCidade,
    getGerencia,
    getLocin,
    getEndereco,
  ]);

  // Mapa completo de todas as UCs (independente do filtro de mês do Lote) para alimentar a Calculadora Individual
  const allUcsDataMap = useMemo(() => {
    const completedBills = bills.filter((b) => b.status === "completed" && b.uc);
    const ucBillsMap = new Map<string, BillData[]>();
    completedBills.forEach((b) => {
      const uc = String(b.uc).trim();
      if (!ucBillsMap.has(uc)) ucBillsMap.set(uc, []);
      ucBillsMap.get(uc)!.push(b);
    });

    const map = new Map<
      string,
      {
        uc: string;
        cidade: string;
        gerencia: string;
        locin: string;
        concessionaria: ConcessionariaType;
        grupoTensao: GrupoTensaoType;
        modalidadeAtual: string;
        mediaCalcInputs: CalculatorInputs;
        monthsEntries: UcMonthEntry[];
      }
    >();

    ucBillsMap.forEach((uBills, uc) => {
      const sortedBills = [...uBills].sort(
        (a, b) => getBillChronologicalKey(a) - getBillChronologicalKey(b),
      );
      const uniqueMonthBillsMap = new Map<number, BillData>();
      sortedBills.forEach((b) => {
        uniqueMonthBillsMap.set(getBillChronologicalKey(b), b);
      });
      const deduplicatedBills = Array.from(uniqueMonthBillsMap.entries())
        .sort((a, b) => a[0] - b[0])
        .map((entry) => entry[1]);

      if (deduplicatedBills.length === 0) return;

      const last12 = deduplicatedBills.slice(-12);
      const lastBill = last12[last12.length - 1];
      const rawMod = (lastBill.modalidadeTarifaria || "").toUpperCase();
      const isVerde = rawMod.includes("VERDE");
      const isAzul = rawMod.includes("AZUL");
      const isBranca = rawMod.includes("BRANCA");
      const isConv = rawMod.includes("CONVENCIONAL");
      const modalidadeAtual = isVerde
        ? "VERDE"
        : isAzul
          ? "AZUL"
          : isBranca
            ? "BRANCA"
            : isConv
              ? "CONVENCIONAL"
              : "AZUL";

      const rawConc = (lastBill.concessionaria || "").toUpperCase();
      const cidadeUc = getCidade(uc, lastBill.cidade).toUpperCase();
      const isElektro =
        rawConc.includes("ELEKTRO") ||
        rawConc.includes("NEOENERGIA") ||
        cidadeUc.includes("TRES LAGOAS") ||
        cidadeUc.includes("TRÊS LAGOAS") ||
        cidadeUc.includes("PARANAIBA") ||
        cidadeUc.includes("PARANAÍBA") ||
        cidadeUc.includes("APARECIDA DO TABOADO") ||
        cidadeUc.includes("CASSILANDIA") ||
        cidadeUc.includes("CASSILÂNDIA");
      const concessionaria: ConcessionariaType = isElektro ? "Elektro" : "Energisa";

      const rawSub = (lastBill.subgrupo || "A4").toUpperCase();
      const grupoTensao: GrupoTensaoType = rawSub.includes("A3A")
        ? "A3a"
        : rawSub.includes("A3")
          ? "A3"
          : "A4";

      let sumConsP = 0;
      let sumConsIntermed = 0;
      let sumConsFP = 0;
      let maxDmp = 0;
      let maxDmfp = 0;
      let sumDemMedP = 0;
      let sumDemMedFP = 0;
      let sumValorTotal = 0;
      const count = last12.length;

      last12.forEach((b) => {
        const cp = parseNum(b.consumoKwhPonta);
        const cint = parseNum(b.consumoKwhIntermediaria);
        const cfp = parseNum(b.consumoKwhForaPonta) || parseNum(b.consumoGrupoB);
        const dmp = parseNum(b.demandaPotenciaMedidaPonta);
        const dmfp = parseNum(b.demandaPotenciaMedidaForaPonta);
        const vt = parseNum(b.valorTotal);

        sumConsP += cp;
        sumConsIntermed += cint;
        sumConsFP += cfp;
        sumDemMedP += dmp;
        sumDemMedFP += dmfp;
        sumValorTotal += vt;
        if (dmp > maxDmp) maxDmp = dmp;
        if (dmfp > maxDmfp) maxDmfp = dmfp;
      });

      const dcpAtual = isVerde ? 0 : Math.max(30, parseNum(lastBill.demandaPontaKW) || 30);
      const dcfpAtual = Math.max(
        30,
        parseNum(lastBill.demandaForaPontaKW) ||
          parseNum(lastBill.demandaTodosPeriodosKW) ||
          30,
      );
      const maxDemandaGeral = Math.max(dcpAtual, dcfpAtual, maxDmp, maxDmfp);
      const defaultTrafo: TrafoCategoryType =
        incluirOptanteGrupoBLote && maxDemandaGeral <= 95
          ? "Até 112,5kVA"
          : "Acima de 112,5kVA";
      const trafo: TrafoCategoryType = ucTrafoOverrides[uc] || defaultTrafo;

      const monthsEntries: UcMonthEntry[] = deduplicatedBills
        .map((b) => {
          const parts = getBillChronologicalParts(b);
          const bMod = (b.modalidadeTarifaria || modalidadeAtual).toUpperCase();
          const bIsVerde = bMod.includes("VERDE");
          const bDcp = bIsVerde
            ? 0
            : parseNum(b.demandaPontaKW) || dcpAtual;
          const bDcfp =
            parseNum(b.demandaForaPontaKW) ||
            parseNum(b.demandaTodosPeriodosKW) ||
            dcfpAtual;
          const bDmp = parseNum(b.demandaPotenciaMedidaPonta);
          const bDmfp = parseNum(b.demandaPotenciaMedidaForaPonta);

          return {
            keyStr: String(parts.key),
            keyNum: parts.key,
            label: parts.label,
            bill: b,
            inputs: {
              ucReferencia: uc,
              referenciaMesKey: String(parts.key),
              referenciaMesLabel: parts.label,
              concessionaria,
              trafo,
              demandaContratadaPonta:
                bDcp === 0 ? (bDmp > 0 ? Math.max(30, Math.ceil(bDmp)) : 0) : bDcp,
              demandaContratadaForaPonta: Math.max(30, bDcfp || 30),
              grupoTensao,
              bandeira: globalBandeiraLote,
              consumoPonta: parseNum(b.consumoKwhPonta),
              consumoIntermediario: parseNum(b.consumoKwhIntermediaria),
              consumoForaPonta:
                parseNum(b.consumoKwhForaPonta) || parseNum(b.consumoGrupoB),
              demandaMedidaPonta: bDmp,
              demandaMedidaForaPonta: bDmfp,
              valorFaturaReal: parseNum(b.valorTotal),
              modalidadeNaFatura: b.modalidadeTarifaria || modalidadeAtual,
            },
          };
        })
        .sort((a, b) => b.keyNum - a.keyNum);

      const mediaCalcInputs: CalculatorInputs = {
        ucReferencia: uc,
        referenciaMesKey: "MEDIA_12M",
        referenciaMesLabel: `Média Últimos 12 Meses (${count} ${count === 1 ? "mês" : "meses"})`,
        concessionaria,
        trafo,
        demandaContratadaPonta:
          dcpAtual === 0 ? (maxDmp > 0 ? Math.max(30, Math.ceil(maxDmp)) : 0) : dcpAtual,
        demandaContratadaForaPonta: dcfpAtual,
        grupoTensao,
        bandeira: globalBandeiraLote,
        consumoPonta: sumConsP / count,
        consumoIntermediario: sumConsIntermed / count,
        consumoForaPonta: sumConsFP / count,
        demandaMedidaPonta: sumDemMedP / count || maxDmp,
        demandaMedidaForaPonta: sumDemMedFP / count || maxDmfp,
        valorFaturaReal: sumValorTotal / count,
        modalidadeNaFatura: modalidadeAtual,
      };

      map.set(uc, {
        uc,
        cidade: getCidade(uc, lastBill.cidade),
        gerencia: getGerencia(uc) || lastBill.gerencia || "GERAL",
        locin: getLocin(uc) || lastBill.locin || "",
        concessionaria,
        grupoTensao,
        modalidadeAtual,
        mediaCalcInputs,
        monthsEntries,
      });
    });

    return map;
  }, [
    bills,
    ucTrafoOverrides,
    globalBandeiraLote,
    incluirOptanteGrupoBLote,
    getCidade,
    getGerencia,
    getLocin,
  ]);

  const allUcsList = useMemo(
    () => Array.from(allUcsDataMap.values()),
    [allUcsDataMap],
  );

  // Dados e referências mensais da UC atualmente selecionada na Calculadora (Aba 1)
  const selectedUcData = useMemo(() => {
    if (
      !calcInputs.ucReferencia ||
      calcInputs.ucReferencia === "EXEMPLO_PLANILHA"
    ) {
      return null;
    }
    return allUcsDataMap.get(calcInputs.ucReferencia) || null;
  }, [allUcsDataMap, calcInputs.ucReferencia]);

  const gerenciasList = useMemo(() => {
    const set = new Set<string>();
    simulacoesLote.forEach((s) => {
      if (s.gerencia && s.gerencia !== "---") set.add(s.gerencia);
    });
    return Array.from(set).sort();
  }, [simulacoesLote]);

  // Filtro de UCs para o seletor/pesquisa da Calculadora (Aba 1)
  const filteredCalculatorUcs = useMemo(() => {
    if (!calcUcSearch.trim()) return allUcsList;
    const term = calcUcSearch.trim().toLowerCase();
    const digitsOnly = term.replace(/\D/g, "");
    return allUcsList.filter((s) => {
      const ucLower = s.uc.toLowerCase();
      const ucDigits = s.uc.replace(/\D/g, "");
      return (
        ucLower.includes(term) ||
        (digitsOnly && ucDigits.includes(digitsOnly)) ||
        s.cidade.toLowerCase().includes(term) ||
        s.locin.toLowerCase().includes(term)
      );
    });
  }, [allUcsList, calcUcSearch]);

  const filteredLote = useMemo(() => {
    return simulacoesLote.filter((s) => {
      if (selectedGerencia !== "TODAS" && s.gerencia !== selectedGerencia) return false;
      if (selectedRecomendacao !== "TODAS" && s.recomendacao !== selectedRecomendacao)
        return false;
      if (searchTerm) {
        const term = searchTerm.trim().toLowerCase();
        const digitsOnly = term.replace(/\D/g, "");
        const ucDigits = s.uc.replace(/\D/g, "");
        if (
          !s.uc.toLowerCase().includes(term) &&
          !(digitsOnly && ucDigits.includes(digitsOnly)) &&
          !s.cidade.toLowerCase().includes(term) &&
          !s.gerencia.toLowerCase().includes(term) &&
          !(s.locin && s.locin.toLowerCase().includes(term))
        ) {
          return false;
        }
      }
      return true;
    });
  }, [simulacoesLote, selectedGerencia, selectedRecomendacao, searchTerm]);

  const kpisLote = useMemo(() => {
    let ecoMensalTotal = 0;
    let countVerde = 0;
    let countAzul = 0;
    let countBranca = 0;
    let countConv = 0;

    simulacoesLote.forEach((s) => {
      if (s.viavelMigrar) {
        ecoMensalTotal += s.economiaMensal;
        if (s.melhorModalidade === "VERDE") countVerde++;
        else if (s.melhorModalidade === "AZUL") countAzul++;
        else if (s.melhorModalidade === "BRANCA") countBranca++;
        else if (s.melhorModalidade === "CONVENCIONAL") countConv++;
      }
    });

    return {
      totalUcs: simulacoesLote.length,
      totalOportunidades: countVerde + countAzul + countBranca + countConv,
      ecoMensalTotal,
      ecoAnualTotal: ecoMensalTotal * 12,
      countVerde,
      countAzul,
      countBranca,
      countConv,
    };
  }, [simulacoesLote]);

  // Carregar dados de uma UC (por padrão utiliza a Média dos Últimos 12 Meses, ou uma referência específica se informada)
  const handleLoadUcIntoCalculator = (ucCode: string, preferredRefKey?: string) => {
    if (ucCode === "EXEMPLO_PLANILHA") {
      setCalcInputs(DEFAULT_CALCULATOR_INPUTS);
      return;
    }
    const ucObj = allUcsDataMap.get(ucCode);
    if (!ucObj) return;

    if (preferredRefKey && preferredRefKey !== "MEDIA_12M") {
      const monthMatch = ucObj.monthsEntries.find(
        (m) => m.keyStr === preferredRefKey,
      );
      if (monthMatch) {
        setCalcInputs(monthMatch.inputs);
        setSelectedSubTab("calculadora_planilha");
        return;
      }
    }

    setCalcInputs(ucObj.mediaCalcInputs);
    setSelectedSubTab("calculadora_planilha");
  };

  // Trocar a referência (Mês/Ano ou Média) da UC já selecionada na Calculadora
  const handleSelectUcReferenceMonth = (refKey: string) => {
    if (!selectedUcData) return;
    if (refKey === "MEDIA_12M") {
      setCalcInputs(selectedUcData.mediaCalcInputs);
      return;
    }
    const foundMonth = selectedUcData.monthsEntries.find(
      (m) => m.keyStr === refKey,
    );
    if (foundMonth) {
      setCalcInputs(foundMonth.inputs);
    }
  };

  // Busca direta por número da UC na Calculadora
  const handleSearchUcInCalculator = (rawValue: string) => {
    setCalcUcSearch(rawValue);
    const trimmed = rawValue.trim();
    if (!trimmed) return;
    const digitsOnly = trimmed.replace(/\D/g, "");
    const exactMatch = allUcsList.find(
      (s) =>
        s.uc.toLowerCase() === trimmed.toLowerCase() ||
        (digitsOnly.length >= 4 && s.uc.replace(/\D/g, "") === digitsOnly),
    );
    if (exactMatch) {
      handleLoadUcIntoCalculator(exactMatch.uc);
    }
  };

  // Salva migração efetivada
  const handleSaveMigracao = () => {
    if (!editingMigracao.uc) return;
    const finalUc = editingMigracao.uc.trim();
    const cidade = getCidade(finalUc);
    const gerencia = getGerencia(finalUc);
    const ecoMes = editingMigracao.economiaEstimadaMes || 0;
    const ecoAnual12m = ecoMes * 12;

    const newObj: MigracaoEfetivada = {
      id: editingMigracao.id || `mig_${Date.now()}_${finalUc}`,
      uc: finalUc,
      cidade,
      gerencia,
      modalidadeAnterior: editingMigracao.modalidadeAnterior || "AZUL",
      modalidadeNova: editingMigracao.modalidadeNova || "VERDE",
      dataMudanca: editingMigracao.dataMudanca || new Date().toISOString().slice(0, 7),
      demandaAnterior: editingMigracao.demandaAnterior || "30",
      demandaNova: editingMigracao.demandaNova || "30",
      economiaEstimadaMes: ecoMes,
      economiaRealizada12m: ecoAnual12m,
      status: (editingMigracao.status as any) || "Implantada",
      observacoes: editingMigracao.observacoes || "",
    };

    const updated = migracoes.some((m) => m.id === newObj.id)
      ? migracoes.map((m) => (m.id === newObj.id ? newObj : m))
      : [newObj, ...migracoes];

    setMigracoes(updated);
    try {
      localStorage.setItem("sanesul_modalidade_migracoes", JSON.stringify(updated));
    } catch {}
    setIsNewMigracaoModalOpen(false);
  };

  const handleDeleteMigracao = (id: string) => {
    const updated = migracoes.filter((m) => m.id !== id);
    setMigracoes(updated);
    try {
      localStorage.setItem("sanesul_modalidade_migracoes", JSON.stringify(updated));
    } catch {}
  };

  // Exportar Excel com os cálculos das 4 modalidades (sem custo de migração)
  const exportSimulacaoExcel = () => {
    let html = `
      <html xmlns:x="urn:schemas-microsoft-com:office:excel">
        <head>
          <meta http-equiv="content-type" content="application/vnd.ms-excel; charset=UTF-8">
          <style>
            table { border-collapse: collapse; font-family: Calibri, sans-serif; font-size: 10pt; }
            th { background-color: #003366; color: #ffffff; font-weight: bold; padding: 8px; border: 1px solid #999; }
            td { padding: 6px; border: 1px solid #ccc; }
            .header-title { font-size: 13pt; font-weight: bold; background-color: #f1f5f9; text-align: center; }
          </style>
        </head>
        <body>
          <table>
            <tr><td colspan="17" class="header-title">SANESUL - SIMULAÇÃO DE MODALIDADE TARIFÁRIA (VERDE / AZUL / CONVENCIONAL / BRANCA)</td></tr>
            <tr><td colspan="17">Data: ${new Date().toLocaleDateString("pt-BR")} | Tarifas com Impostos Incluídos | Bandeira: ${globalBandeiraLote}</td></tr>
            <tr></tr>
            <tr>
              <th>UC</th>
              <th>Referência</th>
              <th>Concessionária</th>
              <th>Cidade</th>
              <th>Gerência</th>
              <th>Grupo</th>
              <th>Trafo</th>
              <th>Modalidade Atual</th>
              <th>Consumo Total (kWh)</th>
              <th>Tarifa Horária Verde (R$)</th>
              <th>Tarifa Horária Azul (R$)</th>
              <th>Tarifa Convencional (R$)</th>
              <th>Tarifa Branca (R$)</th>
              <th>Melhor Opção Tarifária</th>
              <th>Economia Mensal (R$)</th>
              <th>Economia Anual 12m (R$)</th>
              <th>Recomendação</th>
            </tr>
    `;

    filteredLote.forEach((s) => {
      html += `
        <tr>
          <td>${s.uc}</td>
          <td>${s.ucCalcInputs?.referenciaMesLabel || "Média"}</td>
          <td>${s.concessionaria}</td>
          <td>${s.cidade}</td>
          <td>${s.gerencia}</td>
          <td>${s.grupoTensao}</td>
          <td>${s.trafo}</td>
          <td>${s.modalidadeAtual}</td>
          <td>${formatNum(s.consTotal, 2)}</td>
          <td>${formatNum(s.custoVerde, 2)}</td>
          <td>${formatNum(s.custoAzul, 2)}</td>
          <td>${formatNum(s.custoConvencional, 2)}</td>
          <td>${formatNum(s.custoBranca, 2)}</td>
          <td>${s.melhorModalidadeLabel}</td>
          <td>${formatNum(s.economiaMensal, 2)}</td>
          <td>${formatNum(s.economiaAnual, 2)}</td>
          <td>${s.viavelMigrar ? `Migrar p/ ${s.melhorModalidade}` : "Manter Atual"}</td>
        </tr>
      `;
    });

    html += `</table></body></html>`;

    const blob = new Blob([html], { type: "application/vnd.ms-excel;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Sanesul_Simulacao_4_Modalidades_${new Date().toISOString().slice(0, 10)}.xls`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="py-6 space-y-6 animate-fade-in">
      {/* Header Principal */}
      <div className="flex flex-col lg:flex-row justify-between items-start lg:items-center gap-4 bg-white p-6 rounded-2xl border border-slate-200">
        <div>
          <div className="flex items-center gap-2.5 mb-1.5">
            <div className="p-2 bg-emerald-50 text-emerald-700 rounded-xl">
              <GitCompare size={20} />
            </div>
            <h2 className="text-xl font-display font-bold text-slate-900">
              Simulação de Modalidade Tarifária (Modelo Oficial Planilha SANESUL)
            </h2>
          </div>
          <p className="text-xs text-slate-500 max-w-3xl">
            Cálculo comparativo entre <strong>Tarifa Horária Verde</strong>,{" "}
            <strong>Tarifa Horária Azul</strong>, <strong>Tarifa Convencional</strong> e{" "}
            <strong>Tarifa Branca</strong> (Energisa e Elektro · A3, A3a e A4), com{" "}
            <strong>seleção de Mês de Referência por UC</strong>,{" "}
            <strong>Tarifas já com Impostos Incluídos</strong> e{" "}
            <strong>Bandeiras Tarifárias</strong>.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 w-full lg:w-auto">
          <button
            onClick={() => setSelectedSubTab("tabelas_impostos")}
            className="flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-semibold transition-colors border border-slate-200 whitespace-nowrap shrink-0"
          >
            <Sliders size={14} />
            <span>Tabelas Energisa/Elektro & Bandeiras</span>
          </button>

          <button
            onClick={() => {
              setEditingMigracao({
                uc: calcInputs.ucReferencia !== "EXEMPLO_PLANILHA" ? calcInputs.ucReferencia : "",
                modalidadeAnterior: "AZUL",
                modalidadeNova: calcResult.melhorOpcao.id,
                dataMudanca: new Date().toISOString().slice(0, 7),
                status: "Implantada",
                economiaEstimadaMes: 0,
                economiaRealizada12m: 0,
              });
              setIsNewMigracaoModalOpen(true);
            }}
            className="flex items-center gap-1.5 px-3.5 py-2 bg-sanesul-primary hover:bg-sanesul-secondary text-white rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <Plus size={14} />
            <span>Registrar Migração</span>
          </button>

          <button
            onClick={exportSimulacaoExcel}
            className="flex items-center gap-1.5 px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <FileSpreadsheet size={14} />
            <span>Exportar Estudo Excel</span>
          </button>
        </div>
      </div>

      {/* Navegação entre Sub-abas */}
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-200">
        <button
          onClick={() => setSelectedSubTab("calculadora_planilha")}
          className={`flex items-center gap-2 px-4 py-2.5 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 ${
            selectedSubTab === "calculadora_planilha"
              ? "border-sanesul-primary text-sanesul-primary bg-white rounded-t-xl"
              : "border-transparent text-slate-500 hover:text-slate-800"
          }`}
        >
          <Calculator size={15} />
          <span>1. Calculadora Fiel da Planilha (4 Modalidades)</span>
        </button>

        <button
          onClick={() => setSelectedSubTab("simulador_lote")}
          className={`flex items-center gap-2 px-4 py-2.5 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 ${
            selectedSubTab === "simulador_lote"
              ? "border-sanesul-primary text-sanesul-primary bg-white rounded-t-xl"
              : "border-transparent text-slate-500 hover:text-slate-800"
          }`}
        >
          <GitCompare size={15} />
          <span>2. Simulação em Lote de Todas as UCs ({simulacoesLote.length} UCs)</span>
        </button>

        <button
          onClick={() => setSelectedSubTab("tabelas_impostos")}
          className={`flex items-center gap-2 px-4 py-2.5 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 ${
            selectedSubTab === "tabelas_impostos"
              ? "border-sanesul-primary text-sanesul-primary bg-white rounded-t-xl"
              : "border-transparent text-slate-500 hover:text-slate-800"
          }`}
        >
          <Table size={15} />
          <span>3. Tabelas Tarifárias (Energisa / Elektro) e Bandeiras</span>
        </button>

        <button
          onClick={() => setSelectedSubTab("migracoes_efetivadas")}
          className={`flex items-center gap-2 px-4 py-2.5 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 ${
            selectedSubTab === "migracoes_efetivadas"
              ? "border-sanesul-primary text-sanesul-primary bg-white rounded-t-xl"
              : "border-transparent text-slate-500 hover:text-slate-800"
          }`}
        >
          <CheckCircle2 size={15} />
          <span>4. Mudanças Efetivadas ({migracoes.length})</span>
        </button>
      </div>

      {/* =====================================================================
          ABA 1: CALCULADORA FIEL DA PLANILHA (COM SELEÇÃO DE REFERÊNCIA DA UC)
         ===================================================================== */}
      {selectedSubTab === "calculadora_planilha" && (
        <div className="space-y-6">
          {/* Painel de Pesquisa por Nº da UC + Seleção de Referência (Mês/Ano) */}
          <div className="bg-white p-5 rounded-2xl border border-slate-200 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex flex-wrap items-center gap-3 flex-1">
                <span className="text-xs font-bold text-slate-700">
                  Pesquisar por Nº da UC:
                </span>

                <div className="relative min-w-[220px] max-w-xs">
                  <Search
                    size={14}
                    className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"
                  />
                  <input
                    type="text"
                    placeholder="Digite o nº da UC ou Cidade..."
                    value={calcUcSearch}
                    onChange={(e) => handleSearchUcInCalculator(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && filteredCalculatorUcs.length > 0) {
                        handleLoadUcIntoCalculator(filteredCalculatorUcs[0].uc);
                      }
                    }}
                    className="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-xl font-mono font-semibold text-slate-900 focus:outline-hidden focus:border-sanesul-primary"
                  />
                </div>

                <select
                  value={calcInputs.ucReferencia}
                  onChange={(e) => handleLoadUcIntoCalculator(e.target.value)}
                  className="px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-xl text-xs font-semibold text-slate-900 min-w-[270px]"
                >
                  <option value="EXEMPLO_PLANILHA">
                    ★ Exemplo Oficial da Planilha (4.316,00 kWh · Energisa A4)
                  </option>
                  {filteredCalculatorUcs.map((s) => (
                    <option key={s.uc} value={s.uc}>
                      UC {s.uc} — {s.cidade} ({s.concessionaria} · {s.grupoTensao} ·{" "}
                      {s.monthsEntries.length}{" "}
                      {s.monthsEntries.length === 1 ? "ref." : "refs."})
                    </option>
                  ))}
                </select>

                {/* Seletor de Referência (Mês/Ano) da UC Selecionada */}
                {selectedUcData && (
                  <div className="flex items-center gap-2 bg-sky-50/80 border border-sky-200 px-3 py-1.5 rounded-xl">
                    <Calendar size={14} className="text-sanesul-primary shrink-0" />
                    <span className="text-xs font-bold text-slate-700 whitespace-nowrap">
                      Referência da UC:
                    </span>
                    <select
                      value={calcInputs.referenciaMesKey}
                      onChange={(e) => handleSelectUcReferenceMonth(e.target.value)}
                      className="bg-white border border-sky-300 rounded-lg px-2.5 py-1 text-xs font-bold text-sanesul-primary focus:outline-hidden cursor-pointer"
                    >
                      {selectedUcData.monthsEntries.map((m, i) => (
                        <option key={m.keyStr} value={m.keyStr}>
                          {m.label} {i === 0 ? "(Mais Recente)" : ""} —{" "}
                          {formatNum(
                            m.inputs.consumoPonta +
                              m.inputs.consumoIntermediario +
                              m.inputs.consumoForaPonta,
                            0,
                          )}{" "}
                          kWh · Fatura: {formatMoeda(m.inputs.valorFaturaReal || 0)}
                        </option>
                      ))}
                      <option value="MEDIA_12M">
                        📊 {selectedUcData.mediaCalcInputs.referenciaMesLabel} —{" "}
                        {formatNum(
                          selectedUcData.mediaCalcInputs.consumoPonta +
                            selectedUcData.mediaCalcInputs.consumoIntermediario +
                            selectedUcData.mediaCalcInputs.consumoForaPonta,
                          0,
                        )}{" "}
                        kWh/mês
                      </option>
                    </select>
                  </div>
                )}

                {calcUcSearch.trim() && filteredCalculatorUcs.length > 0 && (
                  <button
                    onClick={() => handleLoadUcIntoCalculator(filteredCalculatorUcs[0].uc)}
                    className="px-3 py-1.5 bg-sanesul-primary hover:bg-sanesul-secondary text-white rounded-xl text-xs font-semibold transition-colors whitespace-nowrap"
                  >
                    Carregar UC {filteredCalculatorUcs[0].uc}
                  </button>
                )}

                <button
                  onClick={() => {
                    setCalcUcSearch("");
                    setCalcInputs(DEFAULT_CALCULATOR_INPUTS);
                  }}
                  className="flex items-center gap-1.5 px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-semibold transition-colors"
                >
                  <RotateCcw size={13} />
                  <span>Restaurar Caso Padrão</span>
                </button>
              </div>
            </div>

            {/* Barra Rápida de Referências Mensais da UC Selecionada */}
            {selectedUcData && (
              <div className="pt-3 border-t border-slate-100 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-1.5">
                  <span className="text-[11px] font-bold text-slate-500 mr-1">
                    Alternar Referência de UC {selectedUcData.uc} ({selectedUcData.cidade}):
                  </span>
                  {selectedUcData.monthsEntries.map((m) => {
                    const isSelected = calcInputs.referenciaMesKey === m.keyStr;
                    return (
                      <button
                        key={m.keyStr}
                        onClick={() => handleSelectUcReferenceMonth(m.keyStr)}
                        className={`px-2.5 py-1 rounded-lg text-[11px] font-mono font-bold transition-colors border ${
                          isSelected
                            ? "bg-sanesul-primary text-white border-sanesul-primary shadow-2xs"
                            : "bg-slate-50 hover:bg-slate-100 text-slate-700 border-slate-200"
                        }`}
                      >
                        {m.label}
                      </button>
                    );
                  })}
                  <button
                    onClick={() => handleSelectUcReferenceMonth("MEDIA_12M")}
                    className={`px-2.5 py-1 rounded-lg text-[11px] font-bold transition-colors border ${
                      calcInputs.referenciaMesKey === "MEDIA_12M"
                        ? "bg-emerald-700 text-white border-emerald-700 shadow-2xs"
                        : "bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border-emerald-200"
                    }`}
                  >
                    📊 {selectedUcData.mediaCalcInputs.referenciaMesLabel}
                  </button>
                </div>

                {/* Resumo da Fatura Real na Referência Selecionada */}
                <div className="flex flex-wrap items-center gap-3 text-xs bg-slate-50 px-3.5 py-1.5 rounded-xl border border-slate-200">
                  <span>
                    <strong className="text-slate-600">Ref. Ativa:</strong>{" "}
                    <span className="font-mono font-bold text-sanesul-primary">
                      {calcInputs.referenciaMesLabel}
                    </span>
                  </span>
                  <span className="text-slate-300">|</span>
                  <span>
                    <strong className="text-slate-600">Modalidade na Fatura:</strong>{" "}
                    <span className="font-bold text-slate-800">
                      {calcInputs.modalidadeNaFatura || selectedUcData.modalidadeAtual}
                    </span>
                  </span>
                  {calcInputs.valorFaturaReal !== undefined &&
                    calcInputs.valorFaturaReal > 0 && (
                      <>
                        <span className="text-slate-300">|</span>
                        <span>
                          <strong className="text-slate-600">Valor Real Faturado:</strong>{" "}
                          <span className="font-mono font-bold text-slate-900">
                            {formatMoeda(calcInputs.valorFaturaReal)}
                          </span>
                        </span>
                      </>
                    )}
                </div>
              </div>
            )}
          </div>

          {/* Grid Superior da Planilha: Parâmetros de Entrada + Limites de Ultrapassagem */}
          <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
            {/* Bloco Esquerdo (Parâmetros de Entrada da Planilha) */}
            <div className="xl:col-span-8 bg-white rounded-2xl border border-slate-300 overflow-hidden shadow-2xs">
              {/* Linha 1: Concessionária e TRAFO */}
              <div className="grid grid-cols-4 border-b border-slate-300 text-xs">
                <div className="bg-[#f59e0b] text-red-700 font-bold py-2 px-3 flex items-center justify-center border-r border-slate-300">
                  Concessionária
                </div>
                <div className="p-1.5 border-r border-slate-300 bg-white">
                  <select
                    value={calcInputs.concessionaria}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        concessionaria: e.target.value as ConcessionariaType,
                      })
                    }
                    className="w-full h-full text-center font-semibold text-slate-900 bg-transparent focus:outline-hidden cursor-pointer"
                  >
                    <option value="Energisa">Energisa</option>
                    <option value="Elektro">Elektro</option>
                  </select>
                </div>
                <div className="bg-[#f59e0b] text-red-700 font-bold py-2 px-3 flex items-center justify-center border-r border-slate-300">
                  TRAFO
                </div>
                <div className="p-1.5 bg-white">
                  <select
                    value={calcInputs.trafo}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        trafo: e.target.value as TrafoCategoryType,
                      })
                    }
                    className="w-full h-full text-center font-semibold text-slate-900 bg-transparent focus:outline-hidden cursor-pointer"
                  >
                    <option value="Até 112,5kVA">Até 112,5kVA</option>
                    <option value="Acima de 112,5kVA">Acima de 112,5kVA</option>
                  </select>
                </div>
              </div>

              {/* Linha 2: Demanda Contratada Ponta / Dem. Contr. Fora Ponta / Grupo de Tensão */}
              <div className="grid grid-cols-3 bg-[#d9d9d9] border-b border-slate-300 text-[11px] font-semibold text-slate-800 text-center">
                <div className="py-1.5 px-2 border-r border-slate-300">
                  Demanda Contratada Ponta
                </div>
                <div className="py-1.5 px-2 border-r border-slate-300">
                  Dem. Contr. Fora Ponta
                </div>
                <div className="py-1.5 px-2">Grupo de Tensão</div>
              </div>
              <div className="grid grid-cols-3 border-b border-slate-300 text-xs bg-[#f2f2f2]">
                <div className="p-1.5 border-r border-slate-300 flex items-center justify-center gap-1">
                  <input
                    type="number"
                    value={calcInputs.demandaContratadaPonta}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        demandaContratadaPonta: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-24 text-center font-mono tabular-nums font-bold bg-white border border-slate-300 rounded px-1.5 py-0.5"
                  />
                  <span className="text-slate-600 text-[11px]">kW</span>
                </div>
                <div className="p-1.5 border-r border-slate-300 flex items-center justify-center gap-1">
                  <input
                    type="number"
                    value={calcInputs.demandaContratadaForaPonta}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        demandaContratadaForaPonta: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-24 text-center font-mono tabular-nums font-bold bg-white border border-slate-300 rounded px-1.5 py-0.5"
                  />
                  <span className="text-slate-600 text-[11px]">kW</span>
                </div>
                <div className="p-1.5 bg-[#e6e0ec] flex items-center justify-center">
                  <select
                    value={calcInputs.grupoTensao}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        grupoTensao: e.target.value as GrupoTensaoType,
                      })
                    }
                    className="w-full text-center font-bold text-slate-900 bg-transparent focus:outline-hidden cursor-pointer"
                  >
                    <option value="A4">A4</option>
                    <option value="A3a">A3a</option>
                    <option value="A3">A3</option>
                  </select>
                </div>
              </div>

              {/* Linha 3: Bandeira Tarifária */}
              <div className="grid grid-cols-4 border-b border-slate-300 text-xs bg-[#d9d9d9] items-center">
                <div className="py-2 px-3 font-semibold text-slate-800 text-center border-r border-slate-300">
                  Bandeira
                </div>
                <div className="col-span-3 p-1.5 bg-[#e6e0ec]">
                  <select
                    value={calcInputs.bandeira}
                    onChange={(e) =>
                      setCalcInputs({
                        ...calcInputs,
                        bandeira: e.target.value as BandeiraType,
                      })
                    }
                    className="w-full text-center font-semibold text-slate-900 bg-transparent focus:outline-hidden cursor-pointer"
                  >
                    <option value="Verde">Verde</option>
                    <option value="Amarela">Amarela</option>
                    <option value="Vermelha 1">Vermelha 1</option>
                    <option value="Vermelha 2">Vermelha 2</option>
                    <option value="Escassez Hídrica">Escassez Hídrica</option>
                  </select>
                </div>
              </div>

              {/* Bloco Consumo (Ponta, Intermediário, Fora Ponta) */}
              <div className="grid grid-cols-4 border-b border-slate-300 text-xs">
                <div className="bg-[#d9d9d9] font-semibold text-slate-800 flex items-center justify-center border-r border-slate-300 p-3">
                  Consumo
                </div>
                <div className="col-span-3 divide-y divide-slate-200">
                  <div className="grid grid-cols-3 items-center bg-[#f2f2f2]">
                    <div className="py-1.5 px-3 text-center text-slate-700 border-r border-slate-300">
                      Ponta
                    </div>
                    <div className="col-span-2 p-1.5 flex items-center justify-end gap-1.5 pr-4 bg-white">
                      <input
                        type="number"
                        step="0.01"
                        value={calcInputs.consumoPonta}
                        onChange={(e) =>
                          setCalcInputs({
                            ...calcInputs,
                            consumoPonta: parseFloat(e.target.value) || 0,
                          })
                        }
                        className="w-36 text-right font-mono tabular-nums font-semibold bg-slate-50 border border-slate-300 rounded px-2 py-0.5"
                      />
                      <span className="text-slate-600 text-[11px] w-8">kWh</span>
                    </div>
                  </div>
                  <div className="grid grid-cols-3 items-center bg-[#f2f2f2]">
                    <div className="py-1.5 px-3 text-center text-slate-700 border-r border-slate-300">
                      Intermediário
                    </div>
                    <div className="col-span-2 p-1.5 flex items-center justify-end gap-1.5 pr-4 bg-white">
                      <input
                        type="number"
                        step="0.01"
                        value={calcInputs.consumoIntermediario}
                        onChange={(e) =>
                          setCalcInputs({
                            ...calcInputs,
                            consumoIntermediario: parseFloat(e.target.value) || 0,
                          })
                        }
                        className="w-36 text-right font-mono tabular-nums font-semibold bg-slate-50 border border-slate-300 rounded px-2 py-0.5"
                      />
                      <span className="text-slate-600 text-[11px] w-8">kWh</span>
                    </div>
                  </div>
                  <div className="grid grid-cols-3 items-center bg-[#f2f2f2]">
                    <div className="py-1.5 px-3 text-center text-slate-700 border-r border-slate-300">
                      Fora Ponta
                    </div>
                    <div className="col-span-2 p-1.5 flex items-center justify-end gap-1.5 pr-4 bg-white">
                      <input
                        type="number"
                        step="0.01"
                        value={calcInputs.consumoForaPonta}
                        onChange={(e) =>
                          setCalcInputs({
                            ...calcInputs,
                            consumoForaPonta: parseFloat(e.target.value) || 0,
                          })
                        }
                        className="w-36 text-right font-mono tabular-nums font-semibold bg-slate-50 border border-slate-300 rounded px-2 py-0.5"
                      />
                      <span className="text-slate-600 text-[11px] w-8">kWh</span>
                    </div>
                  </div>
                  <div className="grid grid-cols-3 items-center bg-[#e5e7eb]">
                    <div className="py-1 px-3 text-center text-[11px] font-semibold text-slate-600 border-r border-slate-300">
                      Consumo Total
                    </div>
                    <div className="col-span-2 py-1 pr-4 text-right font-mono tabular-nums font-bold text-slate-800 text-[11px]">
                      {formatNum(calcResult.consTotal, 2)} kWh
                    </div>
                  </div>
                </div>
              </div>

              {/* Bloco Demanda Medida (Ponta e Fora Ponta) */}
              <div className="grid grid-cols-4 text-xs">
                <div className="bg-[#d9d9d9] font-semibold text-slate-800 flex items-center justify-center border-r border-slate-300 p-3">
                  Demanda Medida
                </div>
                <div className="col-span-3 divide-y divide-slate-200">
                  <div className="grid grid-cols-3 items-center bg-[#f2f2f2]">
                    <div className="py-1.5 px-3 text-center text-slate-700 border-r border-slate-300">
                      Ponta
                    </div>
                    <div className="col-span-2 p-1.5 flex items-center justify-end gap-1.5 pr-4 bg-white">
                      <input
                        type="number"
                        step="0.01"
                        value={calcInputs.demandaMedidaPonta}
                        onChange={(e) =>
                          setCalcInputs({
                            ...calcInputs,
                            demandaMedidaPonta: parseFloat(e.target.value) || 0,
                          })
                        }
                        className="w-36 text-right font-mono tabular-nums font-semibold bg-slate-50 border border-slate-300 rounded px-2 py-0.5"
                      />
                      <span className="text-slate-600 text-[11px] w-8">kW</span>
                    </div>
                  </div>
                  <div className="grid grid-cols-3 items-center bg-[#f2f2f2]">
                    <div className="py-1.5 px-3 text-center text-slate-700 border-r border-slate-300">
                      Fora Ponta
                    </div>
                    <div className="col-span-2 p-1.5 flex items-center justify-end gap-1.5 pr-4 bg-white">
                      <input
                        type="number"
                        step="0.01"
                        value={calcInputs.demandaMedidaForaPonta}
                        onChange={(e) =>
                          setCalcInputs({
                            ...calcInputs,
                            demandaMedidaForaPonta: parseFloat(e.target.value) || 0,
                          })
                        }
                        className="w-36 text-right font-mono tabular-nums font-semibold bg-slate-50 border border-slate-300 rounded px-2 py-0.5"
                      />
                      <span className="text-slate-600 text-[11px] w-8">kW</span>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Bloco Direito: Limites de Ultrapassagem */}
            <div className="xl:col-span-4 space-y-4">
              <div className="bg-white rounded-xl border border-slate-300 overflow-hidden text-xs shadow-2xs">
                <div className="bg-[#fde9d9] py-2 px-3 font-bold text-slate-800 text-center border-b border-slate-300">
                  LIMITES DE ULTRAPASSAGEM
                </div>
                <div className="divide-y divide-slate-200">
                  <div className="grid grid-cols-2 py-2 px-4 bg-white">
                    <span className="text-slate-700 font-medium">Ponta</span>
                    <span className="text-right font-mono tabular-nums font-bold text-slate-900">
                      {formatNum(calcResult.limiteUltrapPta, 1)} kW
                    </span>
                  </div>
                  <div className="grid grid-cols-2 py-2 px-4 bg-[#f2f2f2]">
                    <span className="text-slate-700 font-medium">Fora Ponta</span>
                    <span className="text-right font-mono tabular-nums font-bold text-slate-900">
                      {formatNum(calcResult.limiteUltrapFPta, 1)} kW
                    </span>
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* =====================================================================
              PAINEL SUPERIOR: MELHOR OPÇÃO TARIFÁRIA (C16) + RANKING (B20:F23)
             ===================================================================== */}
          <div className="bg-white p-6 rounded-3xl border border-slate-200/90 shadow-xs">
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-center">
              {/* Card Esquerdo: MELHOR OPÇÃO TARIFÁRIA (C16) */}
              <div
                className={`lg:col-span-5 rounded-2xl p-6 border ${calcResult.melhorOpcao.cardTheme.bg} ${calcResult.melhorOpcao.cardTheme.border} flex flex-col justify-between`}
              >
                <div className="flex items-center justify-between mb-3">
                  <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                    MELHOR OPÇÃO TARIFÁRIA (C16)
                  </span>
                  <Award
                    size={20}
                    className={calcResult.melhorOpcao.cardTheme.iconText}
                  />
                </div>

                <div className="mb-4">
                  <span
                    className={`inline-block px-5 py-2 rounded-xl text-sm font-extrabold tracking-wide shadow-2xs ${calcResult.melhorOpcao.solidBtnClass}`}
                  >
                    {calcResult.melhorOpcao.label}
                  </span>
                </div>

                <div>
                  <p className="text-xs font-medium text-slate-500 mb-0.5">
                    Fatura Total Estimada (R$ + Tributos):
                  </p>
                  <p
                    className={`text-3xl font-extrabold font-mono tabular-nums tracking-tight ${calcResult.melhorOpcao.cardTheme.titleText}`}
                  >
                    {formatMoeda(calcResult.melhorOpcao.valorTotal)}
                  </p>
                </div>

                <div
                  className={`mt-4 pt-3 border-t ${calcResult.melhorOpcao.cardTheme.divider} flex items-center justify-between text-xs`}
                >
                  <span className="font-semibold text-slate-600">
                    Economia vs. 3ª Opção (I21 ={" "}
                    {formatNum(calcResult.economiaPercentI21, 2)}%):
                  </span>
                  <span
                    className={`font-mono tabular-nums font-bold ${calcResult.melhorOpcao.cardTheme.subText}`}
                  >
                    Razão H21: {calcResult.razaoH21.toFixed(6)}
                  </span>
                </div>
              </div>

              {/* Tabela Direita: POS. | MODALIDADE TARIFÁRIA | R$ + TRIBUTOS | DIFERENÇA VS. 1ª OPÇÃO */}
              <div className="lg:col-span-7 overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      <th className="py-2.5 px-3 text-left">POS.</th>
                      <th className="py-2.5 px-3 text-left">
                        MODALIDADE TARIFÁRIA (B20:C23)
                      </th>
                      <th className="py-2.5 px-3 text-right">
                        R$ + TRIBUTOS (D20:D23)
                      </th>
                      <th className="py-2.5 px-3 text-right">
                        DIFERENÇA VS. 1ª OPÇÃO (F21:F23)
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {calcResult.rankingQuad.map((op, idx) => {
                      const isFirst = idx === 0;
                      return (
                        <tr
                          key={op.id}
                          className={
                            isFirst
                              ? "bg-emerald-50/30"
                              : "hover:bg-slate-50/70 transition-colors"
                          }
                        >
                          <td className="py-3.5 px-3 font-mono font-bold text-slate-500">
                            {idx + 1}º
                          </td>
                          <td className="py-3.5 px-3">
                            <span
                              className={`inline-block px-3 py-1 rounded-lg text-[11px] font-extrabold border ${op.badgeClass}`}
                            >
                              {op.label}
                            </span>
                            {!op.elegivel && (
                              <span className="ml-2 text-[10px] text-slate-400 font-normal">
                                (Requer Trafo ≤ 112,5kVA)
                              </span>
                            )}
                          </td>
                          <td className="py-3.5 px-3 text-right font-mono tabular-nums font-extrabold text-sm text-slate-900">
                            {formatMoeda(op.valorTotal)}
                          </td>
                          <td className="py-3.5 px-3 text-right font-mono tabular-nums font-bold text-xs">
                            {isFirst ? (
                              <span className="text-emerald-600">
                                MELHOR OPÇÃO (R$ 0,00)
                              </span>
                            ) : (
                              <span className="text-red-600">
                                + {formatMoeda(op.diferencaMelhor)}
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* =====================================================================
              GRID 2x2 DOS 4 BLOCOS ANALÍTICOS DE FATURAMENTO
              (AZUL | VERDE | CONVENCIONAL | BRANCA)
             ===================================================================== */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* 1. BLOCO B26:F34 — TARIFA HORÁRIA AZUL */}
            <div className="bg-white rounded-3xl border border-sky-200 overflow-hidden shadow-xs flex flex-col">
              <div className="bg-[#0077c8] text-white px-6 py-4 flex items-center justify-between">
                <div>
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-sky-100">
                    BLOCO B26:F34
                  </div>
                  <div className="text-base font-extrabold tracking-wide">
                    TARIFA HORÁRIA AZUL
                  </div>
                </div>
                <div className="text-right">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-sky-100">
                    TOTAL R$ + TRIBUTOS (F26)
                  </div>
                  <div className="text-2xl font-extrabold font-mono tabular-nums">
                    {formatMoeda(calcResult.linhasAzul.total)}
                  </div>
                </div>
              </div>

              <div className="p-5 flex-1 overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="border-b border-slate-100 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      <th className="py-2 text-left">ITEM DE FATURAMENTO</th>
                      <th className="py-2 text-right">TARIFAS (C)</th>
                      <th className="py-2 text-right">LEITURAS (D)</th>
                      <th className="py-2 text-right">R$ S/ TRIB. (E)</th>
                      <th className="py-2 text-right">R$ + TRIBUTOS (F)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasAzul.consPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasAzul.consPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasAzul.consPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasAzul.consPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo F.Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasAzul.consFPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasAzul.consFPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasAzul.consFPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasAzul.consFPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Demanda Pta (kW)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasAzul.demPta.tarifa, 5)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasAzul.demPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasAzul.demPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasAzul.demPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Demanda F.Pta (kW)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasAzul.demFPta.tarifa, 5)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasAzul.demFPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasAzul.demFPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasAzul.demFPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-bold text-amber-800">
                        Adic. band. {calcInputs.bandeira}
                      </td>
                      <td className="py-2.5 text-right text-amber-700">
                        {formatNum(calcResult.linhasAzul.bandeira.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasAzul.bandeira.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasAzul.bandeira.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-amber-800">
                        {formatNum(calcResult.linhasAzul.bandeira.rs, 2)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            {/* 2. BLOCO B35:F42 — TARIFA HORÁRIA VERDE */}
            <div className="bg-white rounded-3xl border border-emerald-200 overflow-hidden shadow-xs flex flex-col">
              <div className="bg-[#008a52] text-white px-6 py-4 flex items-center justify-between">
                <div>
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-emerald-100">
                    BLOCO B35:F42
                  </div>
                  <div className="text-base font-extrabold tracking-wide">
                    TARIFA HORÁRIA VERDE
                  </div>
                </div>
                <div className="text-right">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-emerald-100">
                    TOTAL R$ + TRIBUTOS (F35)
                  </div>
                  <div className="text-2xl font-extrabold font-mono tabular-nums">
                    {formatMoeda(calcResult.linhasVerde.total)}
                  </div>
                </div>
              </div>

              <div className="p-5 flex-1 overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="border-b border-slate-100 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      <th className="py-2 text-left">ITEM DE FATURAMENTO</th>
                      <th className="py-2 text-right">TARIFAS (C)</th>
                      <th className="py-2 text-right">LEITURAS (D)</th>
                      <th className="py-2 text-right">R$ S/ TRIB. (E)</th>
                      <th className="py-2 text-right">R$ + TRIBUTOS (F)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasVerde.consPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasVerde.consPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasVerde.consPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasVerde.consPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo F.Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasVerde.consFPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasVerde.consFPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasVerde.consFPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasVerde.consFPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Demanda (kW)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasVerde.dem.tarifa, 5)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasVerde.dem.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasVerde.dem.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasVerde.dem.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-bold text-amber-800">
                        Adic. band. {calcInputs.bandeira}
                      </td>
                      <td className="py-2.5 text-right text-amber-700">
                        {formatNum(calcResult.linhasVerde.bandeira.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasVerde.bandeira.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasVerde.bandeira.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-amber-800">
                        {formatNum(calcResult.linhasVerde.bandeira.rs, 2)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            {/* 3. BLOCO B43:F47 — TARIFA CONVENCIONAL (Optante B) */}
            <div className="bg-white rounded-3xl border border-amber-200 overflow-hidden shadow-xs flex flex-col">
              <div className="bg-[#f59200] text-white px-6 py-4 flex items-center justify-between">
                <div>
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-amber-100">
                    BLOCO B43:F47
                  </div>
                  <div className="text-base font-extrabold tracking-wide">
                    TARIFA CONVENCIONAL (Optante B)
                  </div>
                </div>
                <div className="text-right">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-amber-100">
                    TOTAL R$ + TRIBUTOS (F43)
                  </div>
                  <div className="text-2xl font-extrabold font-mono tabular-nums">
                    {formatMoeda(calcResult.linhasConvencional.total)}
                  </div>
                </div>
              </div>

              <div className="p-5 flex-1 overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="border-b border-slate-100 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      <th className="py-2 text-left">ITEM DE FATURAMENTO</th>
                      <th className="py-2 text-right">TARIFAS (C)</th>
                      <th className="py-2 text-right">LEITURAS (D)</th>
                      <th className="py-2 text-right">R$ S/ TRIB. (E)</th>
                      <th className="py-2 text-right">R$ + TRIBUTOS (F)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasConvencional.cons.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasConvencional.cons.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasConvencional.cons.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasConvencional.cons.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-bold text-amber-800">
                        Adic. band. {calcInputs.bandeira}
                      </td>
                      <td className="py-2.5 text-right text-amber-700">
                        {formatNum(calcResult.linhasConvencional.bandeira.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasConvencional.bandeira.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasConvencional.bandeira.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-amber-800">
                        {formatNum(calcResult.linhasConvencional.bandeira.rs, 2)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            {/* 4. BLOCO B48:F54 — TARIFA BRANCA (Optante B Horo-Sazonal) */}
            <div className="bg-white rounded-3xl border border-purple-200 overflow-hidden shadow-xs flex flex-col">
              <div className="bg-[#7014f2] text-white px-6 py-4 flex items-center justify-between">
                <div>
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-purple-100">
                    BLOCO B48:F54
                  </div>
                  <div className="text-base font-extrabold tracking-wide">
                    TARIFA BRANCA (Optante B Horo-Sazonal)
                  </div>
                </div>
                <div className="text-right">
                  <div className="text-[10px] font-semibold uppercase tracking-wider text-purple-100">
                    TOTAL R$ + TRIBUTOS (F48)
                  </div>
                  <div className="text-2xl font-extrabold font-mono tabular-nums">
                    {formatMoeda(calcResult.linhasBranca.total)}
                  </div>
                </div>
              </div>

              <div className="p-5 flex-1 overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="border-b border-slate-100 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      <th className="py-2 text-left">ITEM DE FATURAMENTO</th>
                      <th className="py-2 text-right">TARIFAS (C)</th>
                      <th className="py-2 text-right">LEITURAS (D)</th>
                      <th className="py-2 text-right">R$ S/ TRIB. (E)</th>
                      <th className="py-2 text-right">R$ + TRIBUTOS (F)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasBranca.consPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasBranca.consPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasBranca.consPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasBranca.consPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo Intermed. (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasBranca.consIntermed.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasBranca.consIntermed.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasBranca.consIntermed.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasBranca.consIntermed.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-semibold text-slate-700">
                        Consumo F.Pta (kWh)
                      </td>
                      <td className="py-2.5 text-right text-slate-600">
                        {formatNum(calcResult.linhasBranca.consFPta.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasBranca.consFPta.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasBranca.consFPta.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-slate-900">
                        {formatNum(calcResult.linhasBranca.consFPta.rs, 2)}
                      </td>
                    </tr>
                    <tr>
                      <td className="py-2.5 font-sans font-bold text-amber-800">
                        Adic. band. {calcInputs.bandeira}
                      </td>
                      <td className="py-2.5 text-right text-amber-700">
                        {formatNum(calcResult.linhasBranca.bandeira.tarifa, 6)}
                      </td>
                      <td className="py-2.5 text-right font-semibold text-slate-800">
                        {formatNum(calcResult.linhasBranca.bandeira.leitura, 2)}
                      </td>
                      <td className="py-2.5 text-right text-slate-500">
                        {formatNum(calcResult.linhasBranca.bandeira.semTrib, 2)}
                      </td>
                      <td className="py-2.5 text-right font-extrabold text-amber-800">
                        {formatNum(calcResult.linhasBranca.bandeira.rs, 2)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* =====================================================================
          ABA 2: SIMULAÇÃO EM LOTE DE TODAS AS UCs (SEM CUSTO DE MIGRAÇÃO)
         ===================================================================== */}
      {selectedSubTab === "simulador_lote" && (
        <div className="space-y-6">
          {/* KPIs do Estudo em Lote */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-semibold text-slate-500">
                  Economia Mensal Projetada (R$)
                </span>
                <TrendingUp size={18} className="text-emerald-600" />
              </div>
              <p className="text-2xl font-bold font-mono tabular-nums text-slate-900">
                {formatMoeda(kpisLote.ecoMensalTotal)}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Soma das UCs com oportunidade de mudança
              </p>
            </div>

            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-semibold text-slate-500">
                  Economia Anual Projetada (12 Meses)
                </span>
                <DollarSign size={18} className="text-emerald-600" />
              </div>
              <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700">
                {formatMoeda(kpisLote.ecoAnualTotal)}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Projeção anual (12 × Economia Mensal)
              </p>
            </div>

            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-semibold text-slate-500">
                  Oportunidades por Modalidade Ideal
                </span>
                <Sparkles size={18} className="text-blue-600" />
              </div>
              <p className="text-2xl font-bold font-mono tabular-nums text-slate-900">
                {kpisLote.totalOportunidades}{" "}
                <span className="text-xs font-normal text-slate-500">
                  de {kpisLote.totalUcs} UCs
                </span>
              </p>
              <p className="text-xs text-slate-500 mt-1">
                {kpisLote.countVerde} Verde · {kpisLote.countAzul} Azul ·{" "}
                {kpisLote.countBranca} Branca · {kpisLote.countConv} Conv.
              </p>
            </div>
          </div>

          {/* Barra de Filtros do Lote */}
          <div className="bg-white p-4 rounded-2xl border border-slate-200 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3 flex-1">
              <div className="relative min-w-[200px] max-w-xs flex-1">
                <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  placeholder="Pesquisar por nº da UC, Cidade, Regional..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-xl font-mono"
                />
              </div>

              {/* Filtro de Referência (Mês/Ano ou Média) */}
              <div className="flex items-center gap-1.5 text-xs bg-sky-50/80 border border-sky-200 px-2.5 py-1 rounded-xl">
                <Calendar size={14} className="text-sanesul-primary" />
                <span className="font-bold text-slate-700">Referência:</span>
                <select
                  value={selectedReferenciaLote}
                  onChange={(e) => setSelectedReferenciaLote(e.target.value)}
                  className="bg-white border border-sky-300 rounded-lg px-2 py-1 text-xs font-bold text-sanesul-primary"
                >
                  <option value="MEDIA_12M">📊 Média Histórica (12m)</option>
                  <option value="ULTIMA_FATURA">⚡ Última Fatura de cada UC</option>
                  {todasReferenciasDisponiveis.map((r) => (
                    <option key={r.keyStr} value={r.keyStr}>
                      📅 {r.label}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex items-center gap-1.5 text-xs">
                <span className="font-semibold text-slate-600">Bandeira:</span>
                <select
                  value={globalBandeiraLote}
                  onChange={(e) => setGlobalBandeiraLote(e.target.value as BandeiraType)}
                  className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold text-slate-800"
                >
                  <option value="Verde">Verde (R$ 0,00)</option>
                  <option value="Amarela">Amarela (R$ 1,874/100kWh)</option>
                  <option value="Vermelha 1">Vermelha 1 (R$ 3,97/100kWh)</option>
                  <option value="Vermelha 2">Vermelha 2 (R$ 9,49/100kWh)</option>
                  <option value="Escassez Hídrica">Escassez Hídrica (R$ 14,20/100kWh)</option>
                </select>
              </div>

              <div className="flex items-center gap-1.5 text-xs">
                <Building size={14} className="text-slate-400" />
                <select
                  value={selectedGerencia}
                  onChange={(e) => setSelectedGerencia(e.target.value)}
                  className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold text-slate-700"
                >
                  <option value="TODAS">Todas as Gerências</option>
                  {gerenciasList.map((g) => (
                    <option key={g} value={g}>
                      {g}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex items-center gap-1.5 text-xs">
                <Filter size={14} className="text-slate-400" />
                <select
                  value={selectedRecomendacao}
                  onChange={(e) => setSelectedRecomendacao(e.target.value)}
                  className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold text-slate-700"
                >
                  <option value="TODAS">Todas as Recomendações</option>
                  <option value="MIGRAR_VERDE">Migrar p/ HORÁRIA VERDE</option>
                  <option value="MIGRAR_AZUL">Migrar p/ HORÁRIA AZUL</option>
                  <option value="MIGRAR_BRANCA">Migrar p/ TARIFA BRANCA</option>
                  <option value="MIGRAR_CONVENCIONAL">Migrar p/ CONVENCIONAL</option>
                  <option value="MANTER">Manter Modalidade Atual</option>
                </select>
              </div>

              <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={incluirOptanteGrupoBLote}
                  onChange={(e) => setIncluirOptanteGrupoBLote(e.target.checked)}
                  className="rounded border-slate-300"
                />
                <span>Habilitar Branca/Convencional (Trafo ≤ 112,5kVA)</span>
              </label>
            </div>
          </div>

          {/* Tabela Comparativa das 4 Modalidades para todas as UCs */}
          <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-600 font-semibold text-[11px]">
                    <th className="py-3 px-3">UC · Referência</th>
                    <th className="py-3 px-3">Cidade · Regional</th>
                    <th className="py-3 px-2 text-center">Trafo</th>
                    <th className="py-3 px-2 text-center">Atual</th>
                    <th className="py-3 px-3 text-right">Horária Verde</th>
                    <th className="py-3 px-3 text-right">Horária Azul</th>
                    <th className="py-3 px-3 text-right">Convencional</th>
                    <th className="py-3 px-3 text-right">Tarifa Branca</th>
                    <th className="py-3 px-3 text-center">Melhor Opção</th>
                    <th className="py-3 px-3 text-right">Econ. Mensal</th>
                    <th className="py-3 px-3 text-right">Econ. Anual (12m)</th>
                    <th className="py-3 px-3 text-center">Ações</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                  {filteredLote.map((s) => (
                    <tr key={s.uc} className="hover:bg-slate-50/90 transition-colors">
                      <td className="py-2.5 px-3 font-sans">
                        <div className="font-mono font-bold text-sanesul-primary">{s.uc}</div>
                        <div className="text-[10px] text-slate-500">
                          {s.concessionaria} · {s.grupoTensao} ·{" "}
                          <span className="font-semibold text-slate-700">
                            {s.ucCalcInputs?.referenciaMesLabel}
                          </span>
                        </div>
                      </td>
                      <td className="py-2.5 px-3 font-sans">
                        <div className="font-semibold text-slate-800">{s.cidade}</div>
                        <div className="text-[10px] text-slate-400">{s.gerencia}</div>
                      </td>
                      <td className="py-2.5 px-2 text-center font-sans">
                        <button
                          onClick={() => handleToggleUcTrafo(s.uc, s.trafo)}
                          className="text-[10px] font-semibold underline text-slate-600 hover:text-sanesul-primary whitespace-nowrap"
                          title="Clique para alternar porte do Transformador (Até 112,5kVA vs Acima de 112,5kVA)"
                        >
                          {s.trafo}
                        </button>
                      </td>
                      <td className="py-2.5 px-2 text-center font-sans font-bold text-slate-800">
                        {s.modalidadeAtual}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right ${
                          s.melhorModalidade === "VERDE"
                            ? "font-bold text-emerald-700 bg-emerald-50/50"
                            : "text-slate-700"
                        }`}
                      >
                        {formatMoeda(s.custoVerde)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right ${
                          s.melhorModalidade === "AZUL"
                            ? "font-bold text-blue-700 bg-blue-50/50"
                            : "text-slate-700"
                        }`}
                      >
                        {formatMoeda(s.custoAzul)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right ${
                          s.trafo !== "Até 112,5kVA"
                            ? "text-slate-300 line-through"
                            : s.melhorModalidade === "CONVENCIONAL"
                              ? "font-bold text-emerald-700 bg-emerald-50/50"
                              : "text-slate-700"
                        }`}
                      >
                        {formatMoeda(s.custoConvencional)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right ${
                          s.trafo !== "Até 112,5kVA"
                            ? "text-slate-300 line-through"
                            : s.melhorModalidade === "BRANCA"
                              ? "font-bold text-emerald-700 bg-emerald-50/50"
                              : "text-slate-700"
                        }`}
                      >
                        {formatMoeda(s.custoBranca)}
                      </td>
                      <td className="py-2.5 px-3 text-center font-sans font-bold text-slate-900">
                        {s.melhorModalidade}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-semibold ${
                          s.economiaMensal > 0 ? "text-emerald-700" : "text-slate-400"
                        }`}
                      >
                        {formatMoeda(s.economiaMensal)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-bold ${
                          s.viavelMigrar ? "text-emerald-700" : "text-slate-400"
                        }`}
                      >
                        {formatMoeda(s.economiaAnual)}
                      </td>
                      <td className="py-2.5 px-3 text-center font-sans">
                        <button
                          onClick={() =>
                            handleLoadUcIntoCalculator(
                              s.uc,
                              s.ucCalcInputs?.referenciaMesKey,
                            )
                          }
                          className="inline-flex items-center gap-1 px-2.5 py-1 bg-slate-100 hover:bg-sanesul-primary hover:text-white text-slate-700 rounded-lg text-[11px] font-semibold transition-colors whitespace-nowrap"
                        >
                          <span>Abrir na Planilha</span>
                          <ArrowUpRight size={12} />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* =====================================================================
          ABA 3: TABELAS TARIFÁRIAS (ENERGISA E ELEKTRO) E BANDEIRAS
         ===================================================================== */}
      {selectedSubTab === "tabelas_impostos" && (
        <div className="space-y-6">
          {/* Quadro 1: Adicional de Bandeiras Tarifárias */}
          <div className="bg-white p-6 rounded-2xl border border-slate-300 space-y-4">
            <div className="flex justify-between items-center border-b border-slate-200 pb-2">
              <h3 className="text-sm font-bold text-slate-900">
                Adicional de Bandeiras Tarifárias (R$/100kWh — Impostos Inclusos)
              </h3>
              <button
                onClick={() => handleSaveSheetParams(DEFAULT_SPREADSHEET_PARAMS)}
                className="text-xs font-semibold text-sanesul-primary hover:underline"
              >
                Restaurar Valores Originais da Planilha
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-xs items-center max-w-2xl">
              <div className="bg-[#ebf1de] p-5 rounded-xl text-center font-bold text-sm text-slate-900">
                Adicional de Bandeiras Tarifárias (R$/100kWh)
              </div>
              <div className="space-y-1.5">
                <div className="flex justify-between items-center bg-[#ebf1de] px-3 py-1.5 rounded">
                  <span className="font-semibold">Verde</span>
                  <input
                    type="number"
                    step="0.01"
                    value={sheetParams.bandeiraVerde100kWh}
                    onChange={(e) =>
                      handleSaveSheetParams({
                        ...sheetParams,
                        bandeiraVerde100kWh: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-28 text-right font-mono tabular-nums font-bold bg-white border border-slate-300 rounded px-2 py-0.5"
                  />
                </div>
                <div className="flex justify-between items-center bg-[#ffffe0] px-3 py-1.5 rounded">
                  <span className="font-semibold">Amarela</span>
                  <input
                    type="number"
                    step="0.001"
                    value={sheetParams.bandeiraAmarela100kWh}
                    onChange={(e) =>
                      handleSaveSheetParams({
                        ...sheetParams,
                        bandeiraAmarela100kWh: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-28 text-right font-mono tabular-nums font-bold bg-white border border-slate-300 rounded px-2 py-0.5"
                  />
                </div>
                <div className="flex justify-between items-center bg-[#f79646] text-slate-900 px-3 py-1.5 rounded">
                  <span className="font-semibold">Vermelha 1</span>
                  <input
                    type="number"
                    step="0.01"
                    value={sheetParams.bandeiraVermelha1_100kWh}
                    onChange={(e) =>
                      handleSaveSheetParams({
                        ...sheetParams,
                        bandeiraVermelha1_100kWh: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-28 text-right font-mono tabular-nums font-bold bg-white border border-slate-300 rounded px-2 py-0.5"
                  />
                </div>
                <div className="flex justify-between items-center bg-[#ff0000] text-white px-3 py-1.5 rounded">
                  <span className="font-semibold">Vermelha 2</span>
                  <input
                    type="number"
                    step="0.01"
                    value={sheetParams.bandeiraVermelha2_100kWh}
                    onChange={(e) =>
                      handleSaveSheetParams({
                        ...sheetParams,
                        bandeiraVermelha2_100kWh: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-28 text-right font-mono tabular-nums font-bold bg-white text-slate-900 border border-slate-300 rounded px-2 py-0.5"
                  />
                </div>
                <div className="flex justify-between items-center bg-black text-white px-3 py-1.5 rounded">
                  <span className="font-semibold">Escassez Hídrica</span>
                  <input
                    type="number"
                    step="0.01"
                    value={sheetParams.bandeiraEscassezHidrica100kWh}
                    onChange={(e) =>
                      handleSaveSheetParams({
                        ...sheetParams,
                        bandeiraEscassezHidrica100kWh: parseFloat(e.target.value) || 0,
                      })
                    }
                    className="w-28 text-right font-mono tabular-nums font-bold bg-white text-slate-900 border border-slate-300 rounded px-2 py-0.5"
                  />
                </div>
              </div>
            </div>
          </div>

          {/* Quadro 2: Tabela Completa ENERGISA e ELEKTRO (A3, A3a, A4) */}
          <div className="bg-white p-6 rounded-2xl border border-slate-300 space-y-4 overflow-x-auto">
            <h3 className="text-sm font-bold text-slate-900">
              Tabela de Tarifas (Impostos Já Incluídos) — ENERGISA e ELEKTRO (A3, A3a e A4)
            </h3>
            <table className="w-full text-xs border-collapse border border-slate-400">
              <thead>
                <tr className="bg-slate-100 border-b border-slate-400">
                  <th className="py-2 px-3 text-left border-r border-slate-400">Concessionária</th>
                  <th colSpan={3} className="py-2 px-3 text-center border-r border-slate-400 font-bold">
                    ENERGISA
                  </th>
                  <th colSpan={3} className="py-2 px-3 text-center font-bold">
                    ELEKTRO
                  </th>
                </tr>
                <tr className="bg-slate-50 border-b border-slate-400 font-bold text-slate-800">
                  <th className="py-2 px-3 text-left border-r border-slate-400">Modalidade / Posto</th>
                  <th className="py-2 px-3 text-right border-r border-slate-300">Energisa A3</th>
                  <th className="py-2 px-3 text-right border-r border-slate-300">Energisa A3a</th>
                  <th className="py-2 px-3 text-right border-r border-slate-400">Energisa A4</th>
                  <th className="py-2 px-3 text-right border-r border-slate-300">Elektro A3</th>
                  <th className="py-2 px-3 text-right border-r border-slate-300">Elektro A3a</th>
                  <th className="py-2 px-3 text-right">Elektro A4</th>
                </tr>
              </thead>
              <tbody className="font-mono tabular-nums">
                {(
                  [
                    { section: "TARIFA HORÁRIA AZUL", bg: "bg-[#95b3d7]" },
                    { key: "azulConsumoPta", label: "Consumo Pta (kWh)" },
                    { key: "azulConsumoFPta", label: "Consumo F.Pta (kWh)" },
                    { key: "azulDemandaPta", label: "Demanda Pta (kW)" },
                    { key: "azulDemandaFPta", label: "Demanda F.Pta (kW)" },
                    { section: "TARIFA HORÁRIA VERDE", bg: "bg-[#d8e4bc]" },
                    { key: "verdeConsumoPta", label: "Consumo Pta (kWh)" },
                    { key: "verdeConsumoFPta", label: "Consumo F.Pta (kWh)" },
                    { key: "verdeDemanda", label: "Demanda (kW)" },
                    { section: "TARIFA CONVENCIONAL", bg: "bg-[#d9d9d9]" },
                    { key: "convencionalConsumo", label: "Consumo (kWh)" },
                    { section: "TARIFA BRANCA", bg: "bg-white" },
                    { key: "brancaConsumoPta", label: "Consumo Pta (kWh)" },
                    { key: "brancaConsumoIntermed", label: "Consumo Intermed. (kWh)" },
                    { key: "brancaConsumoFPta", label: "Consumo F.Pta (kWh)" },
                  ] as const
                ).map((row, idx) => {
                  if ("section" in row) {
                    return (
                      <tr
                        key={idx}
                        className={`${row.bg} border-y border-slate-400 font-sans font-bold text-slate-900`}
                      >
                        <td colSpan={7} className="py-1.5 px-3">
                          {row.section}
                        </td>
                      </tr>
                    );
                  }
                  const k = row.key as keyof SubgroupTariffRates;
                  return (
                    <tr key={k} className="border-b border-slate-200 bg-[#ffffe0]">
                      <td className="py-1.5 px-3 font-sans font-medium text-slate-800 border-r border-slate-400 bg-[#f2f2f2]">
                        {row.label}
                      </td>
                      {(["Energisa", "Elektro"] as const).map((conc) =>
                        (["A3", "A3a", "A4"] as const).map((grp) => (
                          <td
                            key={`${conc}_${grp}_${k}`}
                            className="p-1 border-r border-slate-300 text-right"
                          >
                            <input
                              type="number"
                              step="0.00001"
                              value={sheetParams.tarifas[conc][grp][k]}
                              onChange={(e) => {
                                const val = parseFloat(e.target.value) || 0;
                                handleSaveSheetParams({
                                  ...sheetParams,
                                  tarifas: {
                                    ...sheetParams.tarifas,
                                    [conc]: {
                                      ...sheetParams.tarifas[conc],
                                      [grp]: {
                                        ...sheetParams.tarifas[conc][grp],
                                        [k]: val,
                                      },
                                    },
                                  },
                                });
                              }}
                              className="w-24 text-right font-mono tabular-nums bg-white border border-slate-300 rounded px-1.5 py-0.5"
                            />
                          </td>
                        )),
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* =====================================================================
          ABA 4: ACOMPANHAMENTO DE MUDANÇAS EFETIVADAS
         ===================================================================== */}
      {selectedSubTab === "migracoes_efetivadas" && (
        <div className="space-y-6">
          <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-50 text-slate-600 font-semibold text-[11px] border-b border-slate-200">
                    <th className="py-3 px-4">UC</th>
                    <th className="py-3 px-3">Cidade · Gerência</th>
                    <th className="py-3 px-3">Transição</th>
                    <th className="py-3 px-3">Efetivação</th>
                    <th className="py-3 px-3 text-right">Economia Mensal</th>
                    <th className="py-3 px-3 text-right">Economia Anual (12m)</th>
                    <th className="py-3 px-3 text-center">Status</th>
                    <th className="py-3 px-4 text-center">Ações</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {migracoes.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="py-12 text-center text-slate-400">
                        Nenhuma alteração de modalidade cadastrada ainda.
                      </td>
                    </tr>
                  ) : (
                    migracoes.map((m) => (
                      <tr key={m.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 font-bold font-mono text-sanesul-primary">
                          {m.uc}
                        </td>
                        <td className="py-3 px-3">
                          <div className="font-semibold text-slate-800">{m.cidade}</div>
                          <div className="text-[10px] text-slate-400">{m.gerencia}</div>
                        </td>
                        <td className="py-3 px-3 font-semibold">
                          {m.modalidadeAnterior} → {m.modalidadeNova}
                        </td>
                        <td className="py-3 px-3 font-mono tabular-nums">{m.dataMudanca}</td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-semibold text-emerald-700">
                          {formatMoeda(m.economiaEstimadaMes)}
                        </td>
                        <td className="py-3 px-3 text-right font-mono tabular-nums font-bold text-emerald-800">
                          {formatMoeda(m.economiaRealizada12m || m.economiaEstimadaMes * 12)}
                        </td>
                        <td className="py-3 px-3 text-center font-semibold">{m.status}</td>
                        <td className="py-3 px-4 text-center">
                          <button
                            onClick={() => handleDeleteMigracao(m.id)}
                            className="p-1.5 text-slate-400 hover:text-red-600 rounded-lg"
                          >
                            <Trash2 size={14} />
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* MODAL REGISTRAR NOVA MIGRAÇÃO EFETIVADA */}
      {isNewMigracaoModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-3xl max-w-lg w-full p-6 md:p-8 space-y-4 shadow-2xl border border-slate-200">
            <div className="flex justify-between items-start border-b border-slate-200 pb-3">
              <div>
                <h3 className="text-lg font-bold text-slate-900">
                  Registrar Alteração de Modalidade Tarifária
                </h3>
                <p className="text-xs text-slate-500">
                  Cadastre a migração realizada para acompanhar a economia gerada.
                </p>
              </div>
              <button
                onClick={() => setIsNewMigracaoModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 font-bold"
              >
                ✕
              </button>
            </div>

            <div className="space-y-3 text-xs">
              <div>
                <label className="text-[11px] font-semibold text-slate-600 block mb-1">
                  Número da UC:
                </label>
                <input
                  type="text"
                  value={editingMigracao.uc || ""}
                  onChange={(e) => setEditingMigracao({ ...editingMigracao, uc: e.target.value })}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono font-bold"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="text-[11px] font-semibold text-slate-600 block mb-1">
                    Modalidade Anterior:
                  </label>
                  <select
                    value={editingMigracao.modalidadeAnterior}
                    onChange={(e) =>
                      setEditingMigracao({ ...editingMigracao, modalidadeAnterior: e.target.value })
                    }
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-bold"
                  >
                    <option value="AZUL">AZUL</option>
                    <option value="VERDE">VERDE</option>
                    <option value="CONVENCIONAL">CONVENCIONAL</option>
                    <option value="BRANCA">BRANCA</option>
                  </select>
                </div>
                <div>
                  <label className="text-[11px] font-semibold text-slate-600 block mb-1">
                    Nova Modalidade:
                  </label>
                  <select
                    value={editingMigracao.modalidadeNova}
                    onChange={(e) =>
                      setEditingMigracao({ ...editingMigracao, modalidadeNova: e.target.value })
                    }
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-bold"
                  >
                    <option value="VERDE">VERDE</option>
                    <option value="AZUL">AZUL</option>
                    <option value="BRANCA">BRANCA</option>
                    <option value="CONVENCIONAL">CONVENCIONAL</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="text-[11px] font-semibold text-slate-600 block mb-1">
                  Economia Mensal Estimada (R$):
                </label>
                <input
                  type="number"
                  value={editingMigracao.economiaEstimadaMes || ""}
                  onChange={(e) =>
                    setEditingMigracao({
                      ...editingMigracao,
                      economiaEstimadaMes: parseFloat(e.target.value) || 0,
                    })
                  }
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono tabular-nums font-bold"
                />
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-3 border-t border-slate-200">
              <button
                onClick={() => setIsNewMigracaoModalOpen(false)}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-semibold"
              >
                Cancelar
              </button>
              <button
                onClick={handleSaveMigracao}
                className="px-4 py-2 bg-sanesul-primary hover:bg-sanesul-secondary text-white rounded-xl text-xs font-semibold"
              >
                Salvar Registro
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
