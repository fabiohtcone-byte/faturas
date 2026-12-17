import * as XLSX from "xlsx";
import Papa from "papaparse";
import { BillData } from "../types";
import { UC_MIGRATION_MAP } from "../uc_migration";

export const NETWORK_SHARE_PATH = "\\\\10.100.100.114\\Sicone_app\\Faturas\\DADOS EXTRAIDOS";

export const normalizeHeaderKey = (str: any): string =>
  String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");

export const normalizeUcString = (val: any): string => {
  if (val === undefined || val === null) return "";
  let s = String(val).trim();
  // Se vier em notação científica comum em planilhas Excel (ex: 8.9431905152e+10 ou 8.94319E+10)
  if (/^[0-9]+(\.[0-9]+)?[eE]\+[0-9]+$/.test(s)) {
    try {
      s = BigInt(Math.round(Number(s))).toString();
    } catch {
      s = Number(s).toFixed(0);
    }
  }
  // Remove sufixo decimal gerado pelo Excel para números (ex: "89431905152.0" -> "89431905152")
  s = s.replace(/\.0+$/, "");
  // Remove pontos, traços, barras e espaços
  s = s.replace(/[\.\-\/\s]/g, "");
  // Verifica no mapa de migração
  if (UC_MIGRATION_MAP[s]) {
    s = UC_MIGRATION_MAP[s];
  }
  return s;
};

export const formatMonth = (month: string | number): string => {
  if (!month) return "";
  let normalized = month.toString().toLowerCase().trim();
  if (normalized.includes("/")) {
    normalized = normalized.split("/")[0].trim();
  }

  const monthMap: Record<string, string> = {
    "01": "Janeiro",
    "1": "Janeiro",
    janeiro: "Janeiro",
    jan: "Janeiro",
    "02": "Fevereiro",
    "2": "Fevereiro",
    fevereiro: "Fevereiro",
    fev: "Fevereiro",
    "03": "Março",
    "3": "Março",
    março: "Março",
    marco: "Março",
    mar: "Março",
    "04": "Abril",
    "4": "Abril",
    abril: "Abril",
    abr: "Abril",
    "05": "Maio",
    "5": "Maio",
    maio: "Maio",
    mai: "Maio",
    "06": "Junho",
    "6": "Junho",
    junho: "Junho",
    jun: "Junho",
    "07": "Julho",
    "7": "Julho",
    julho: "Julho",
    jul: "Julho",
    "08": "Agosto",
    "8": "Agosto",
    agosto: "Agosto",
    ago: "Agosto",
    "09": "Setembro",
    "9": "Setembro",
    setembro: "Setembro",
    set: "Setembro",
    "10": "Outubro",
    outubro: "Outubro",
    out: "Outubro",
    "11": "Novembro",
    novembro: "Novembro",
    nov: "Novembro",
    "12": "Dezembro",
    dezembro: "Dezembro",
    dez: "Dezembro",
  };

  return monthMap[normalized] || month.toString();
};

export const parseValue = (val: any): number => {
  if (val === undefined || val === null) return 0;
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  const str = String(val).trim();
  if (!str) return 0;
  // Trata formato brasileiro 1.234,56 ou internacional 1234.56
  const clean = str.replace(/[R$\s]/g, "");
  if (clean.includes(",") && clean.includes(".")) {
    return parseFloat(clean.replace(/\./g, "").replace(",", ".")) || 0;
  }
  if (clean.includes(",")) {
    return parseFloat(clean.replace(",", ".")) || 0;
  }
  return parseFloat(clean) || 0;
};

export const COLUMN_ALIASES: Record<string, string> = {
  nomedoarquivo: "fileName",
  arquivo: "fileName",
  filename: "fileName",
  nomearquivo: "fileName",
  planilha: "fileName",
  uc: "uc",
  unidadeconsumidora: "uc",
  codigocliente: "uc",
  matricula: "uc",
  numerocliente: "uc",
  instalacao: "uc",
  codinstalacao: "uc",
  gerencia: "gerencia",
  locins: "locin",
  locin: "locin",
  cidade: "cidade",
  municipio: "cidade",
  endereco: "endereco",
  endereço: "endereco",
  enderecocompleto: "endereco",
  endereçocompleto: "endereco",
  logradouro: "endereco",
  rua: "endereco",
  address: "endereco",
  local: "endereco",
  localidade: "endereco",
  end: "endereco",
  enderecoimovel: "endereco",
  endereçodoimovel: "endereco",
  enderecodoimovel: "endereco",
  enderecouc: "endereco",
  endereçouc: "endereco",
  enderecodaunidade: "endereco",
  localizacao: "endereco",
  localização: "endereco",
  bairro: "endereco",
  tipo: "tipo",
  mercado: "mercado",
  concessionaria: "concessionaria",
  distribuidora: "concessionaria",
  mesreferencia: "mesReferencia",
  mesref: "mesReferencia",
  mes: "mesReferencia",
  referencia: "mesReferencia",
  anoleitura: "anoLeitura",
  ano: "anoLeitura",
  vencimento: "dataVencimento",
  datavencimento: "dataVencimento",
  notafiscal: "numeroNotaFiscal",
  numeronotafiscal: "numeroNotaFiscal",
  nf: "numeroNotaFiscal",
  numeronf: "numeroNotaFiscal",
  modalidadetarifaria: "modalidadeTarifaria",
  modalidade: "modalidadeTarifaria",
  tarifa: "modalidadeTarifaria",
  subgrupo: "subgrupo",
  valortotal: "valorTotal",
  valortotalr: "valorTotal",
  valortotalfatura: "valorTotal",
  totalfatura: "valorTotal",
  valorapagar: "valorTotal",
  demandacontratadapontakw: "demandaPontaKW",
  demandapontakw: "demandaPontaKW",
  demandacontratadaponta: "demandaPontaKW",
  demandacontratadaforapontakw: "demandaForaPontaKW",
  demandaforapontakw: "demandaForaPontaKW",
  demandacontratadaforaponta: "demandaForaPontaKW",
  demandatodosperiodoskw: "demandaTodosPeriodosKW",
  demandatodosperiodos: "demandaTodosPeriodosKW",
  demandamedidapontakw: "demandaPotenciaMedidaPonta",
  demandamedidaponta: "demandaPotenciaMedidaPonta",
  valordemandamedidapontar: "valorDemandaPotenciaMedidaPonta",
  demandamedidaforapontakw: "demandaPotenciaMedidaForaPonta",
  demandamedidaforaponta: "demandaPotenciaMedidaForaPonta",
  valordemandamedidaforapontar: "valorDemandaPotenciaMedidaForaPonta",
  consumoemkwhgrupob: "consumoKwhGrupoB",
  consumoemkwhgrupobkwh: "consumoKwhGrupoB",
  consumoemkwhgrupobr: "consumoKwhGrupoB",
  consumokwhgrupob: "consumoKwhGrupoB",
  consumogrupobkwh: "consumoKwhGrupoB",
  consumogrupob: "consumoKwhGrupoB",
  consumogrupobemkwh: "consumoKwhGrupoB",
  consumoemkwhb: "consumoKwhGrupoB",
  consumokwhb: "consumoKwhGrupoB",
  consumobkwh: "consumoKwhGrupoB",
  consumob: "consumoKwhGrupoB",
  consumoativogrupob: "consumoKwhGrupoB",
  consumofaturadogrupob: "consumoKwhGrupoB",
  consumomedidogrupob: "consumoKwhGrupoB",
  consumototalgrupob: "consumoKwhGrupoB",
  consumodogrupob: "consumoKwhGrupoB",
  consumoemkwhdogrupob: "consumoKwhGrupoB",
  consumogrupobr: "consumoKwhGrupoB",
  valorconsumoemkwhgrupob: "valorConsumoKwhGrupoB",
  valorconsumoemkwhgrupobr: "valorConsumoKwhGrupoB",
  valorconsumogrupobr: "valorConsumoKwhGrupoB",
  valorconsumogrupob: "valorConsumoKwhGrupoB",
  valorconsumokwhgrupob: "valorConsumoKwhGrupoB",
  valorconsumokwhgrupobr: "valorConsumoKwhGrupoB",
  valordoconsumogrupob: "valorConsumoKwhGrupoB",
  valordoconsumoemkwhgrupob: "valorConsumoKwhGrupoB",
  valorconsumob: "valorConsumoKwhGrupoB",
  valorconsumobr: "valorConsumoKwhGrupoB",
  valorgrupobr: "valorConsumoKwhGrupoB",
  valorgrupob: "valorConsumoKwhGrupoB",
  consumorgrupob: "valorConsumoKwhGrupoB",
  consumorgrupobr: "valorConsumoKwhGrupoB",
  consumopontakwh: "consumoKwhPonta",
  consumoemkwhponta: "consumoKwhPonta",
  valorconsumopontar: "valorConsumoKwhPonta",
  consumoemkwhintermediaria: "consumoKwhIntermediaria",
  consumointermediariakwh: "consumoKwhIntermediaria",
  consumointermediaria: "consumoKwhIntermediaria",
  consumointermediario: "consumoKwhIntermediaria",
  consumoforapontakwh: "consumoKwhForaPonta",
  consumoemkwhforaponta: "consumoKwhForaPonta",
  valorconsumoforapontar: "valorConsumoKwhForaPonta",
  demandanaoconsumidapontakw: "demandaPotenciaNaoConsumidaPonta",
  valordemandanaoconsumidapontar: "valorDemandaPotenciaNaoConsumidaPonta",
  demandanaoconsumidaforapontakw: "demandaPotenciaNaoConsumidaFPonta",
  valordemandanaoconsumidaforapontar: "valorDemandaPotenciaNaoConsumidaFPonta",
  ultrapassagempontakw: "demandaPotenciaAtivaUltrapPonta",
  valorultrapassagempontar: "valorDemandaPotenciaAtivaUltrapPonta",
  ultrapassagemforapontakw: "demandaPotenciaAtivaUltrapFPonta",
  valorultrapassagemforapontar: "valorDemandaPotenciaAtivaUltrapFPonta",
  reativaexcedentepontakvarh: "energiaReativaExcedPonta",
  valorreativaexcedentepontar: "valorEnergiaReativaExcedPonta",
  reativaexcedenteforapontakvarh: "energiaReativaExcedFPonta",
  valorreativaexcedenteforapontar: "valorEnergiaReativaExcedFPonta",
  gdiouckwh: "energiaAtvInjetadaGDIOUC",
  valorgdioucr: "valorEnergiaAtvInjetadaGDIOUC",
  gdimuckwh: "energiaAtvInjetadaGDIMUC",
  valorgdimucr: "valorEnergiaAtvInjetadaGDIMUC",
  energiainjetadakwh: "energiaInjetadaKwh",
  energiacompensadakwh: "energiaCompensadaKwh",
  saldoacumuladogd: "saldoAcumuladoGD",
  saldoacumulado: "saldoAcumuladoGD",
  saldoacumuladogdkwh: "saldoAcumuladoGD",
  saldoatualgd: "saldoAcumuladoGD",
  saldoatual: "saldoAcumuladoGD",
  cipr: "cip",
  cip: "cip",
  outrosencargosr: "outrosEncargos",
  outrosencargos: "outrosEncargos",
  pisr: "pis",
  pis: "pis",
  cofinsr: "cofins",
  cofins: "cofins",
  icmsr: "icms",
  icms: "icms",
};

export interface ProcessFileResult {
  fileName: string;
  bills: BillData[];
  greenAdjustedCount: number;
}

/**
 * Converte linhas de uma planilha (XLSX, XLS ou CSV) em BillData[]
 */
export const parseSheetRows = (
  rowsData: any[][],
  sourceFileName: string,
  ucMappings: any[] = [],
  ucInfoMap: Map<string, any> = new Map(),
  ucsLivre: Set<string> = new Set(),
  ucsOper: Set<string> = new Set()
): { bills: BillData[]; greenAdjustedCount: number } => {
  if (!rowsData || rowsData.length < 2) {
    return { bills: [], greenAdjustedCount: 0 };
  }

  const rawHeaders = rowsData[0] as string[];
  const rows = rowsData.slice(1);
  let greenAdjustedCount = 0;

  const bills: BillData[] = rows
    .filter((row) => row && row.some((val) => val !== undefined && val !== null && String(val).trim() !== ""))
    .map((row, index) => {
      const billData: any = {
        id: crypto.randomUUID(),
        fileName: sourceFileName ? `${sourceFileName}_Linha_${index + 1}` : `Planilha_Linha_${index + 1}`,
        status: "completed",
        createdAt: Date.now() + index,
        tipo: "normal",
      };

      rawHeaders.forEach((header, colIndex) => {
        const rawHeader = String(header || "").trim();
        const normHeader = normalizeHeaderKey(rawHeader);
        let targetKey = COLUMN_ALIASES[normHeader];

        if (!targetKey) {
          if (normHeader.includes("grupob") || (normHeader.includes("grupo") && normHeader.includes("b"))) {
            if (normHeader.includes("valor") || normHeader.includes("r$") || normHeader.includes("rs")) {
              targetKey = "valorConsumoKwhGrupoB";
            } else if (normHeader.includes("consumo")) {
              targetKey = "consumoKwhGrupoB";
            }
          }
        }

        if (targetKey) {
          const val = row[colIndex];
          billData[targetKey] = val !== undefined && val !== null ? String(val).trim() : "";
        }
      });

      // Normaliza UC
      const cleanUc = normalizeUcString(billData.uc);
      billData.uc = cleanUc;

      // Normaliza Mês e Ano (extraindo o ano da referência se vier no formato MM/AAAA ou Mês/AA antes de formatar)
      const rawMesRef = String(billData.mesReferencia || "").trim();
      if (!billData.anoLeitura && rawMesRef) {
        const match4DigitYear = rawMesRef.match(/\b(20\d{2})\b/);
        if (match4DigitYear) {
          billData.anoLeitura = match4DigitYear[1];
        } else if (rawMesRef.includes("/")) {
          const parts = rawMesRef.split("/");
          const lastPart = parts[parts.length - 1].trim();
          if (/^\d{2}$/.test(lastPart)) {
            billData.anoLeitura = `20${lastPart}`;
          }
        }
      }

      if (billData.mesReferencia) {
        billData.mesReferencia = formatMonth(billData.mesReferencia);
      }
      if (billData.anoLeitura) {
        const matchYear = String(billData.anoLeitura).match(/\d{4}/);
        if (matchYear) billData.anoLeitura = matchYear[0];
      }

      // Fallback pelo nome do arquivo (ex: Energisa_202510.xlsx) caso mês ou ano não estejam preenchidos na linha
      if ((!billData.mesReferencia || !billData.anoLeitura) && sourceFileName) {
        const ymMatch = sourceFileName.match(/(202\d)(0[1-9]|1[0-2])/);
        if (ymMatch) {
          if (!billData.anoLeitura) billData.anoLeitura = ymMatch[1];
          if (!billData.mesReferencia) billData.mesReferencia = formatMonth(ymMatch[2]);
        }
      }

      // Grupo B
      const valConsumoB = billData.consumoKwhGrupoB || billData.consumoGrupoB || billData.consumoKwh || "";
      if (valConsumoB !== "") {
        const cleanVal = String(valConsumoB).trim();
        billData.consumoKwhGrupoB = cleanVal;
        billData.consumoGrupoB = cleanVal;
        billData.consumoKwh = cleanVal;
      }
      if (billData.valorConsumoKwhGrupoB) {
        billData.valorConsumoKwhGrupoB = String(billData.valorConsumoKwhGrupoB).trim();
      }

      // Mapeamento de Cidade, LOCIN, Gerência e Endereço
      const mapping = ucMappings.find((m) => String(m.uc) === cleanUc);
      if (mapping) {
        billData.gerencia = mapping.gerencia;
        billData.locin = mapping.locin;
        if (!billData.cidade) billData.cidade = mapping.cidade;
        if (!billData.endereco && mapping.endereco) billData.endereco = mapping.endereco;
      }
      if (!billData.endereco) {
        const knownInfo = ucInfoMap.get(cleanUc);
        if (knownInfo?.endereco) billData.endereco = knownInfo.endereco;
      }

      // Modalidade VERDE: Demanda Contratada Ponta é SEMPRE 0 (não há contratação na ponta)
      const modTarifaria = (billData.modalidadeTarifaria || "").toUpperCase();
      if (modTarifaria.includes("VERDE") || cleanUc === "163738105109") {
        billData.demandaPontaKW = "0";
        greenAdjustedCount++;
      }

      // Limpa saldo GD
      if (billData.saldoAcumuladoGD) {
        billData.saldoAcumuladoGD = String(billData.saldoAcumuladoGD).replace(/\./g, "").trim();
      }

      // Mercado Livre vs Cativo
      if (cleanUc && ucsLivre.has(cleanUc)) {
        billData.mercado = "LIVRE";
        billData.tipo = "LIVRE";
        if (!modTarifaria.includes("LIVRE")) {
          billData.modalidadeTarifaria = billData.modalidadeTarifaria
            ? `${billData.modalidadeTarifaria} - LIVRE`
            : "LIVRE";
        }
      } else {
        billData.mercado = "CATIVO";
      }

      if (cleanUc && ucsOper.has(cleanUc)) {
        billData.tipo = "OPER";
      }

      // ID determinístico para atualização transparente
      const normMes = formatMonth(billData.mesReferencia);
      if (cleanUc && normMes && billData.anoLeitura) {
        billData.id = `${cleanUc}_${normMes}_${billData.anoLeitura}`;
      }

      return billData as BillData;
    });

  return { bills, greenAdjustedCount };
};

/**
 * Lê um arquivo individual de planilha (XLSX, XLS ou CSV)
 */
export const readSpreadsheetFile = async (
  file: File,
  ucMappings: any[] = [],
  ucInfoMap: Map<string, any> = new Map(),
  ucsLivre: Set<string> = new Set(),
  ucsOper: Set<string> = new Set()
): Promise<ProcessFileResult> => {
  const fileName = file.name;
  const isCsv = fileName.toLowerCase().endsWith(".csv");

  if (isCsv) {
    return new Promise((resolve, reject) => {
      Papa.parse(file, {
        header: false,
        skipEmptyLines: true,
        complete: (results) => {
          try {
            const { bills, greenAdjustedCount } = parseSheetRows(
              results.data as any[][],
              fileName,
              ucMappings,
              ucInfoMap,
              ucsLivre,
              ucsOper
            );
            resolve({ fileName, bills, greenAdjustedCount });
          } catch (err) {
            reject(err);
          }
        },
        error: (err) => reject(err),
      });
    });
  }

  // Arquivo XLSX / XLS
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, { type: "array" });
  let allBills: BillData[] = [];
  let totalGreenAdjusted = 0;

  const mergedById = new Map<string, BillData>();
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false }) as any[][];
    if (data.length > 1) {
      const { bills, greenAdjustedCount } = parseSheetRows(
        data,
        `${fileName} [${sheetName}]`,
        ucMappings,
        ucInfoMap,
        ucsLivre,
        ucsOper
      );
      for (const b of bills) {
        const existing = mergedById.get(b.id);
        if (!existing) {
          mergedById.set(b.id, b);
        } else {
          const merged: any = { ...existing };
          for (const [k, v] of Object.entries(b)) {
            if (v !== undefined && v !== null && String(v).trim() !== "") {
              merged[k] = v;
            }
          }
          mergedById.set(b.id, merged as BillData);
        }
      }
      totalGreenAdjusted += greenAdjustedCount;
    }
  }
  allBills = Array.from(mergedById.values());

  return {
    fileName,
    bills: allBills,
    greenAdjustedCount: totalGreenAdjusted,
  };
};

/**
 * Escaneia recursivamente um FileSystemDirectoryHandle e retorna todos os arquivos .xlsx, .xls e .csv
 */
export const scanDirectoryFiles = async (
  dirHandle: any,
  maxFiles = 500
): Promise<File[]> => {
  const files: File[] = [];

  const readDir = async (handle: any) => {
    if (files.length >= maxFiles) return;
    for await (const entry of handle.values()) {
      if (entry.kind === "file") {
        const lower = entry.name.toLowerCase();
        if (
          lower.endsWith(".xlsx") ||
          lower.endsWith(".xls") ||
          lower.endsWith(".csv")
        ) {
          try {
            const f = await entry.getFile();
            files.push(f);
            if (files.length >= maxFiles) break;
          } catch (e) {
            console.warn("Erro ao obter arquivo do entry:", entry.name, e);
          }
        }
      } else if (entry.kind === "directory") {
        // Escaneia subpastas
        await readDir(entry);
      }
    }
  };

  await readDir(dirHandle);
  return files;
};

/**
 * Armazena o handle no IndexedDB para permitir re-sincronização com 1 clique
 */
const DB_NAME = "sicone_network_handles";
const STORE_NAME = "handles";

export const saveSavedDirectoryHandle = async (handle: any) => {
  try {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    return new Promise<void>((resolve, reject) => {
      request.onsuccess = () => {
        const db = request.result;
        const tx = db.transaction(STORE_NAME, "readwrite");
        const store = tx.objectStore(STORE_NAME);
        store.put(handle, "dados_extraidos_handle");
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      };
      request.onerror = () => reject(request.error);
    });
  } catch (err) {
    console.warn("Não foi possível salvar handle no IndexedDB:", err);
  }
};

export const getSavedDirectoryHandle = async (): Promise<any | null> => {
  try {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    return new Promise((resolve) => {
      request.onsuccess = () => {
        const db = request.result;
        const tx = db.transaction(STORE_NAME, "readonly");
        const store = tx.objectStore(STORE_NAME);
        const getReq = store.get("dados_extraidos_handle");
        getReq.onsuccess = () => resolve(getReq.result || null);
        getReq.onerror = () => resolve(null);
      };
      request.onerror = () => resolve(null);
    });
  } catch (err) {
    console.warn("Não foi possível carregar handle do IndexedDB:", err);
    return null;
  }
};

/**
 * Colunas estritamente existentes na tabela 'bills' do PostgreSQL / Supabase
 */
export const ALLOWED_DB_COLUMNS = new Set([
  'id', 'created_at', 'file_name', 'uc', 'demanda_ponta_kw', 'demanda_fora_ponta_kw',
  'demanda_potencia_medida_ponta', 'demanda_potencia_medida_fora_ponta', 'ano_leitura',
  'mes_referencia', 'data_vencimento', 'consumo_kwh_ponta', 'consumo_kwh_fora_ponta',
  'consumo_grupo_b', 'valor_consumo_kwh_ponta', 'valor_consumo_kwh_fora_ponta',
  'valor_total', 'cidade', 'gerencia', 'locin', 'mercado', 'demanda_todos_periodos_kw',
  'demanda_potencia_nao_consumida_ponta', 'demanda_potencia_nao_consumida_f_ponta',
  'demanda_potencia_ativa_ultrap_ponta', 'demanda_potencia_ativa_ultrap_f_ponta',
  'energia_reativa_exced_ponta', 'energia_reativa_exced_f_ponta', 'energia_injetada_kwh',
  'energia_compensada_kwh', 'valor_demanda_potencia_medida_ponta',
  'valor_demanda_potencia_medida_fora_ponta', 'valor_demanda_potencia_nao_consumida_ponta',
  'valor_demanda_potencia_nao_consumida_f_ponta', 'valor_demanda_potencia_ativa_ultrap_ponta',
  'valor_demanda_potencia_ativa_ultrap_f_ponta', 'valor_energia_reativa_exced_ponta',
  'valor_energia_reativa_exced_f_ponta', 'energia_atv_injetada_gdi_ouc',
  'valor_energia_atv_injetada_gdi_ouc', 'energia_atv_injetada_gdi_muc',
  'valor_energia_atv_injetada_gdi_muc', 'cip', 'outros_encargos', 'pis', 'cofins',
  'icms', 'concessionaria', 'numero_nota_fiscal', 'modalidade_tarifaria',
  'subgrupo', 'tipo', 'status', 'consumo_kwh_intermediaria', 'saldo_acumulado_gd', 'endereco'
]);

const CAMEL_TO_SNAKE_MAP: Record<string, string> = {
  fileName: "file_name",
  demandaPontaKW: "demanda_ponta_kw",
  demandaForaPontaKW: "demanda_fora_ponta_kw",
  demandaPotenciaMedidaPonta: "demanda_potencia_medida_ponta",
  demandaPotenciaMedidaForaPonta: "demanda_potencia_medida_fora_ponta",
  anoLeitura: "ano_leitura",
  mesReferencia: "mes_referencia",
  consumoKwhPonta: "consumo_kwh_ponta",
  consumoKwhIntermediaria: "consumo_kwh_intermediaria",
  consumoKwhForaPonta: "consumo_kwh_fora_ponta",
  consumoGrupoB: "consumo_grupo_b",
  consumoKwhGrupoB: "consumo_grupo_b",
  consumoKwh: "consumo_grupo_b",
  valorConsumoKwhPonta: "valor_consumo_kwh_ponta",
  valorConsumoKwhForaPonta: "valor_consumo_kwh_fora_ponta",
  valorTotal: "valor_total",
  demandaTodosPeriodosKW: "demanda_todos_periodos_kw",
  demandaTodosPeriodos: "demanda_todos_periodos_kw",
  demandaPotenciaNaoConsumidaPonta: "demanda_potencia_nao_consumida_ponta",
  demandaPotenciaNaoConsumidaFPonta: "demanda_potencia_nao_consumida_f_ponta",
  demandaPotenciaAtivaUltrapPonta: "demanda_potencia_ativa_ultrap_ponta",
  demandaPotenciaAtivaUltrapFPonta: "demanda_potencia_ativa_ultrap_f_ponta",
  energiaReativaExcedPonta: "energia_reativa_exced_ponta",
  energiaReativaExcedFPonta: "energia_reativa_exced_f_ponta",
  energiaInjetadaKwh: "energia_injetada_kwh",
  energiaCompensadaKwh: "energia_compensada_kwh",
  saldoAcumuladoGD: "saldo_acumulado_gd",
  valorDemandaPotenciaMedidaPonta: "valor_demanda_potencia_medida_ponta",
  valorDemandaPotenciaMedidaForaPonta: "valor_demanda_potencia_medida_fora_ponta",
  valorDemandaPotenciaNaoConsumidaPonta: "valor_demanda_potencia_nao_consumida_ponta",
  valorDemandaPotenciaNaoConsumidaFPonta: "valor_demanda_potencia_nao_consumida_f_ponta",
  valorDemandaPotenciaAtivaUltrapPonta: "valor_demanda_potencia_ativa_ultrap_ponta",
  valorDemandaPotenciaAtivaUltrapFPonta: "valor_demanda_potencia_ativa_ultrap_f_ponta",
  valorEnergiaReativaExcedPonta: "valor_energia_reativa_exced_ponta",
  valorEnergiaReativaExcedFPonta: "valor_energia_reativa_exced_f_ponta",
  energiaAtvInjetadaGDIOUC: "energia_atv_injetada_gdi_ouc",
  valorEnergiaAtvInjetadaGDIOUC: "valor_energia_atv_injetada_gdi_ouc",
  energiaAtvInjetadaGDIMUC: "energia_atv_injetada_gdi_muc",
  valorEnergiaAtvInjetadaGDIMUC: "valor_energia_atv_injetada_gdi_muc",
  outrosEncargos: "outros_encargos",
  numeroNotaFiscal: "numero_nota_fiscal",
  modalidadeTarifaria: "modalidade_tarifaria",
  dataVencimento: "data_vencimento",
  endereco: "endereco",
};

/**
 * Sanitiza qualquer objeto de fatura garantindo compatibilidade de 100% com o PostgREST
 * Mapeando todas as chaves (camelCase ou snake_case) para as colunas existentes no Supabase
 * e evitando colunas inexistentes que causam o erro PGRST204 (ex: user_id, error, locins)
 */
export const cleanBillForCloudDb = (raw: Record<string, any>): Record<string, any> => {
  const clean: Record<string, any> = {};

  // 1. Processa chaves existentes diretas
  for (const [k, v] of Object.entries(raw)) {
    if (k === 'locins' && !raw.locin) {
      clean.locin = String(v ?? '');
    } else if (k === 'consumo_kwh_grupo_b' && !raw.consumo_grupo_b) {
      clean.consumo_grupo_b = String(v ?? '');
    } else if (ALLOWED_DB_COLUMNS.has(k)) {
      clean[k] = v !== undefined && v !== null ? String(v) : null;
    }
  }

  // 2. Mapeia campos camelCase caso venham de objetos BillData diretos
  for (const [camelKey, snakeCol] of Object.entries(CAMEL_TO_SNAKE_MAP)) {
    if ((clean[snakeCol] === undefined || clean[snakeCol] === null || clean[snakeCol] === '') && raw[camelKey] !== undefined && raw[camelKey] !== null) {
      clean[snakeCol] = String(raw[camelKey]);
    }
  }

  // 3. Fallbacks inteligentes para campos essenciais e endereço
  if (!clean.energia_injetada_kwh && clean.energia_atv_injetada_gdi_ouc) {
    clean.energia_injetada_kwh = clean.energia_atv_injetada_gdi_ouc;
  }
  if (!clean.energia_compensada_kwh && clean.energia_atv_injetada_gdi_muc) {
    clean.energia_compensada_kwh = clean.energia_atv_injetada_gdi_muc;
  }
  if (!clean.energia_atv_injetada_gdi_ouc && clean.energia_injetada_kwh) {
    clean.energia_atv_injetada_gdi_ouc = clean.energia_injetada_kwh;
  }
  if (!clean.energia_atv_injetada_gdi_muc && clean.energia_compensada_kwh) {
    clean.energia_atv_injetada_gdi_muc = clean.energia_compensada_kwh;
  }
  if (!clean.consumo_grupo_b && (raw.consumoKwhGrupoB || raw.consumoKwh)) {
    clean.consumo_grupo_b = String(raw.consumoKwhGrupoB || raw.consumoKwh);
  }

  // Remove explicitamente colunas que causam erro PGRST204 no cache de schema
  delete (clean as any).user_id;
  delete (clean as any).error;
  delete (clean as any).locins;
  delete (clean as any).consumo_kwh_grupo_b;
  delete (clean as any).valor_consumo_kwh_grupo_b;

  // Normaliza o mês de referência para padrão "Janeiro", "Fevereiro", etc.
  if (clean.mes_referencia) {
    clean.mes_referencia = formatMonth(clean.mes_referencia);
  }

  // Modalidade VERDE: Demanda contratada na ponta é 0 kW
  const modTarifa = String(clean.modalidade_tarifaria || '').toUpperCase();
  if (modTarifa.includes("VERDE") || String(clean.uc || '') === "163738105109") {
    clean.demanda_ponta_kw = "0";
  }

  // ID determinístico baseado em UC + Mês + Ano para garantir atualização transparente
  if (clean.uc && clean.mes_referencia && clean.ano_leitura) {
    const cleanUc = String(clean.uc).replace(/[\.\-\/\s]/g, "");
    if (cleanUc) {
      clean.id = `${cleanUc}_${clean.mes_referencia}_${clean.ano_leitura}`;
    }
  }

  if (!clean.id) {
    clean.id = crypto.randomUUID();
  }
  if (!clean.file_name) {
    clean.file_name = "Fatura";
  }
  if (!clean.status) {
    clean.status = "completed";
  }
  return clean;
};

/**
 * Grava lotes de faturas na nuvem com fallback inteligente item a item se houver falha
 */
export const upsertBillsBatchToCloud = async (
  supabaseClient: any,
  billsList: any[],
  chunkSize = 50
): Promise<{ success: number; failed: number; error: any | null }> => {
  if (!billsList || billsList.length === 0) {
    return { success: 0, failed: 0, error: null };
  }

  // Limpa e sanitiza todos os registros
  const cleanedBills = billsList.map((b) => cleanBillForCloudDb(b));

  // Deduplica por ID dentro do lote para evitar o erro do PostgreSQL:
  // "ON CONFLICT DO UPDATE command cannot affect row a second time"
  const billsById = new Map<string, any>();
  for (const b of cleanedBills) {
    if (b.id) {
      billsById.set(b.id, b);
    }
  }
  const uniqueBills = Array.from(billsById.values());

  let successCount = 0;
  let failedCount = 0;
  let lastError: any = null;

  for (let i = 0; i < uniqueBills.length; i += chunkSize) {
    const chunk = uniqueBills.slice(i, i + chunkSize);
    const { error } = await supabaseClient.from("bills").upsert(chunk);
    if (!error) {
      successCount += chunk.length;
    } else {
      console.warn(`[Cloud DB] Erro no lote ${i}-${i + chunk.length}, tentando individualmente:`, error.message);
      for (const singleBill of chunk) {
        const { error: singleErr } = await supabaseClient.from("bills").upsert([singleBill]);
        if (!singleErr) {
          successCount++;
        } else {
          failedCount++;
          lastError = singleErr;
          console.error(`[Cloud DB] Falha ao gravar fatura individual ${singleBill.id}:`, singleErr.message);
        }
      }
    }
  }

  return { success: successCount, failed: failedCount, error: lastError };
};

