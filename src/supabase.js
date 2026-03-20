import { createClient } from '@supabase/supabase-js'

const SUPABASE_URL = 'https://cdpqyxlicfxkzidvbvex.supabase.co'
const SUPABASE_ANON_KEY = 'sb_publishable_N_bkqXAO-k4ObpzbgBcdYg_vdq0Kd57'

export const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY)
