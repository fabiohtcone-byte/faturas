-- Migration: Add endereco to uc_mappings and bills
ALTER TABLE public.bills ADD COLUMN IF NOT EXISTS endereco TEXT;
ALTER TABLE public.bills ADD COLUMN IF NOT EXISTS consumo_kwh_intermediaria TEXT;
ALTER TABLE public.uc_mappings ADD COLUMN IF NOT EXISTS endereco TEXT;
