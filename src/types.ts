export interface BillData {
  id: string;
  fileName: string;
  uc: string;
  demandaPontaKW: string;
  demandaForaPontaKW: string;
  demandaPotenciaMedidaPonta: string;
  demandaPotenciaMedidaForaPonta: string;
  anoLeitura: string;
  mesReferencia: string;
  consumoKwhPonta: string;
  consumoKwhIntermediaria?: string;
  consumoKwhForaPonta: string;
  consumoKwhGrupoB?: string;
  consumoGrupoB?: string;
  consumoKwh?: string;
  valorConsumoKwhPonta: string;
  valorConsumoKwhForaPonta: string;
  valorConsumoKwhGrupoB?: string;
  valorTotal: string;
  cidade: string;
  endereco?: string;
  demandaTodosPeriodosKW?: string;
  demandaPotenciaNaoConsumidaPonta: string;
  demandaPotenciaNaoConsumidaFPonta: string;
  demandaPotenciaAtivaUltrapPonta: string;
  demandaPotenciaAtivaUltrapFPonta: string;
  energiaReativaExcedPonta: string;
  energiaReativaExcedFPonta: string;
  energiaInjetadaKwh?: string;
  energiaCompensadaKwh?: string;
  saldoAcumuladoGD?: string;
  valorDemandaPotenciaMedidaPonta: string;
  valorDemandaPotenciaMedidaForaPonta: string;
  valorDemandaPotenciaNaoConsumidaPonta: string;
  valorDemandaPotenciaNaoConsumidaFPonta: string;
  valorDemandaPotenciaAtivaUltrapPonta: string;
  valorDemandaPotenciaAtivaUltrapFPonta: string;
  valorEnergiaReativaExcedPonta: string;
  valorEnergiaReativaExcedFPonta: string;
  energiaAtvInjetadaGDIOUC: string;
  valorEnergiaAtvInjetadaGDIOUC: string;
  energiaAtvInjetadaGDIMUC: string;
  valorEnergiaAtvInjetadaGDIMUC: string;
  cip: string;
  outrosEncargos: string;
  pis?: string;
  cofins?: string;
  icms?: string;
  concessionaria?: string;
  numeroNotaFiscal?: string;
  modalidadeTarifaria?: string;
  subgrupo?: string;
  tipo?: string;
  mercado?: string;
  gerencia?: string;
  locin?: string;
  dataVencimento?: string;
  createdAt?: number;
  status: 'pending' | 'processing' | 'completed' | 'error';
  error?: string;
  file?: File;
  progress?: number;
  abortController?: AbortController;
  name?: string; // This is added during grouping/mapping
}

export interface AgrupadoraData {
  id: string;
  nome: string;
  concessionaria: string;
  ucs: string[];
}

export interface UCLocinMapping {
  uc: string;
  gerencia: string;
  locin: string;
  cidade: string;
  endereco?: string;
}
