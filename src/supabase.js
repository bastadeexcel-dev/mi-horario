import { createClient } from "@supabase/supabase-js";

// Las claves se leen de variables de entorno (archivo .env.local en local,
// y de la config de Vercel en producción). NUNCA se escriben directo acá,
// así el código puede subir a GitHub sin exponer nada sensible.
const url = import.meta.env.VITE_SUPABASE_URL;
const anonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

// Si faltan las claves, la app igual funciona (solo que sin guardar en la nube).
export const supabaseHabilitado = Boolean(url && anonKey);

export const supabase = supabaseHabilitado ? createClient(url, anonKey) : null;
