import { createClient } from '@supabase/supabase-js';

const supabaseUrl = (import.meta as any).env.VITE_SUPABASE_URL;
const supabaseAnonKey = (import.meta as any).env.VITE_SUPABASE_ANON_KEY;

export const supabase = createClient(supabaseUrl || '', supabaseAnonKey || '');

export type Profile = {
  id: string;
  full_name: string;
  role: string;
  distributor: string;
  created_at?: string;
};

export type Submission = {
  id: string;
  user_id: string;
  shop_name: string;
  area: string;
  city: string;
  distributor: string;
  channel: string;
  submitted_by: string;
  submitted_at: string;
};

export type SubmissionPhoto = {
  id: string;
  submission_id: string;
  slot_number: number;
  slot_label: string;
  storage_path: string;
  public_url: string;
  uploaded_at: string;
};

export const DISTRIBUTORS = [
  'Rauf Sons',
  'Green Way Marketing',
  'Liaqat Ali Traders',
  'SYNERGY TRADERS PVT LTD',
  'A&H Enterprises'
];

export const ROLES = ['TSE', 'ASM', 'RSM', 'Admin'];

export const CHANNELS = [
  'Retail',
  'LMT',
  'Pharmacy',
  'Pan Shop',
  'Gen Store',
  'Bakery',
  'Lrg Grocery',
  'Wholesale'
];

export const PHOTO_SLOTS = [
  { number: 1, label: 'Shop Facia', required: true },
  { number: 2, label: 'Inside Shop / Category Shelf', required: false },
  { number: 3, label: 'Secondary Display', required: false },
  { number: 4, label: 'POSM / Poster', required: false },
  { number: 5, label: 'Hotspot Zone Shot', required: false },
];
