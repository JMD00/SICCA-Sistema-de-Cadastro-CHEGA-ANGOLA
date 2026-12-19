import 'dotenv/config';
import express, { type Request, type Response } from 'express';
import path from 'node:path';
import fs from 'node:fs/promises';
import crypto from 'node:crypto';
import { createServer as createViteServer } from 'vite';
import JSZip from 'jszip';
import { z } from 'zod';
import { and, asc, desc, eq, gte, ilike, lte, or, sql } from 'drizzle-orm';
import { db } from './src/db/index.ts';
import {
  auditoria,
  cidadaos,
  configuracoes,
  municipios,
  profiles,
  sessions,
} from './src/db/schema.ts';
import { FICTIONAL_CITIZENS } from './src/db/seed-data.ts';
import {
  MASTER_ADMIN_EMAIL,
  logAudit,
  requireApproved,
  requireAuth,
  requireRoles,
  type AuthRequest,
} from './src/middleware/auth.ts';
import {
  generateSessionToken,
  hashPassword,
  hashSessionToken,
  verifyPassword,
} from './src/server/password.ts';
import {
  MUNICIPIOS_PADRAO,
  calculateAge,
  isValidBi,
  normalizeBi,
  normalizeIdentityText,
  sanitizeFilename,
} from './src/shared/angola.ts';
import type { CidadaoDTO } from './src/shared/types.ts';
import { generateNominalPdf, type SheetGroup } from './src/server/pdf.ts';
import { generateNominalExcel } from './src/server/excel.ts';
import {
  generateImportTemplateExcel,
  parseExcelImport,
} from './src/server/excel-import.ts';
import {
  buildRelatorio,
  generateReportExcel,
  generateReportPdf,
} from './src/server/report.ts';
import {
  extractCitizenFromImages,
  type OcrImageInput,
} from './src/server/ocr.ts';

const PORT = Number(process.env['PORT'] || 3000);
const app = express();
app.disable('x-powered-by');
app.use(express.json({ limit: '10mb' }));

// Security headers (no X-Frame-Options so AI Studio preview iframe works seamlessly)
app.use((_req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  next();
});

const DEFAULT_TITULO_1 = 'COMISSÃO INSTALADORA DO PROJECTO POLÍTICO';
const DEFAULT_TITULO_2 = 'CHEGA - ANGOLA';
const DEFAULT_LOGO_URL = '/assets/aistudio/image_61608d40.png';

let seedPromise: Promise<void> | null = null;
async function ensureSeeded(): Promise<void> {
  if (!seedPromise) {
    seedPromise = (async () => {
      try {
        // Ensure all 21 provinces & 326 municipalities (Lei n.º 14/24) are present
        const munCountRes = await db
          .select({ count: sql<number>`count(*)::int` })
          .from(municipios)
          .where(eq(municipios.ativo, true));
        if ((munCountRes[0]?.count ?? 0) < MUNICIPIOS_PADRAO.length) {
          await db
            .insert(municipios)
            .values(
              MUNICIPIOS_PADRAO.map((m) => ({
                nome: m.nome,
                provincia: m.provincia,
                ativo: true,
              }))
            )
            .onConflictDoNothing();
        }

        // Seed fictional sample records only if the citizens table is empty
        const cidCountRes = await db
          .select({ count: sql<number>`count(*)::int` })
          .from(cidadaos);
        if ((cidCountRes[0]?.count ?? 0) === 0) {
          await insertFictionalCitizens();
        }
      } catch (err) {
        console.error('Lazy seed error:', err);
        seedPromise = null;
      }
    })();
  }
  await seedPromise;
}

async function insertFictionalCitizens(): Promise<number> {
  const allMun = await db.select().from(municipios);
  const munMap = new Map<string, { id: number; provincia: string }>();
  for (const m of allMun) {
    munMap.set(`${m.nome.toLowerCase()}|${m.provincia.toLowerCase()}`, {
      id: m.id,
      provincia: m.provincia,
    });
  }

  let inserted = 0;
  for (const c of FICTIONAL_CITIZENS) {
    const key = `${c.municipioNome.toLowerCase()}|${c.provinciaResidencia.toLowerCase()}`;
    const mun = munMap.get(key);
    if (!mun) continue;
    const res = await db
      .insert(cidadaos)
      .values({
        nomeCompleto: c.nomeCompleto,
        biNumero: normalizeBi(c.biNumero),
        dataEmissaoBi: c.dataEmissaoBi,
        dataNascimento: c.dataNascimento,
        provinciaNascimento: c.provinciaNascimento,
        naturalidade: c.naturalidade,
        residencia: c.residencia,
        municipioId: mun.id,
        provinciaResidencia: mun.provincia,
        consentimento: true,
        consentimentoData: new Date(),
        arquivado: false,
      })
      .onConflictDoNothing()
      .returning({ id: cidadaos.id });
    if (res.length > 0) inserted++;
  }
  return inserted;
}

async function getConfigValue(chave: string): Promise<string | null> {
  const rows = await db
    .select({ valor: configuracoes.valor })
    .from(configuracoes)
    .where(eq(configuracoes.chave, chave))
    .limit(1);
  return rows[0]?.valor ?? null;
}

async function getLogoAsset(): Promise<{
  bytes: Uint8Array | null;
  mime: 'image/png' | 'image/jpeg';
  extension: 'png' | 'jpeg';
  url: string;
}> {
  const custom = await getConfigValue('logo_data_uri');
  if (custom && /^data:image\/(png|jpeg|jpg);base64,/.test(custom)) {
    const isJpeg = custom.startsWith('data:image/jpeg') || custom.startsWith('data:image/jpg');
    const base64 = custom.slice(custom.indexOf(',') + 1);
    return {
      bytes: new Uint8Array(Buffer.from(base64, 'base64')),
      mime: isJpeg ? 'image/jpeg' : 'image/png',
      extension: isJpeg ? 'jpeg' : 'png',
      url: custom,
    };
  }
  try {
    const filePath = path.resolve(
      process.cwd(),
      'public',
      'assets',
      'aistudio',
      'image_61608d40.png'
    );
    const buf = await fs.readFile(filePath);
    return {
      bytes: new Uint8Array(buf),
      mime: 'image/png',
      extension: 'png',
      url: DEFAULT_LOGO_URL,
    };
  } catch {
    return {
      bytes: null,
      mime: 'image/png',
      extension: 'png',
      url: DEFAULT_LOGO_URL,
    };
  }
}

function validateCitizenDates(dataNascimento: string, dataEmissaoBi: string): string | null {
  const todayStr = new Date().toISOString().slice(0, 10);
  if (dataNascimento > todayStr) {
    return 'A data de nascimento não pode ser futura.';
  }
  const age = calculateAge(dataNascimento);
  if (age === null || age < 18) {
    return 'A idade mínima para registo é de 18 anos.';
  }
  if (dataEmissaoBi > todayStr) {
    return 'A data de emissão do B.I. não pode ser futura.';
  }
  if (dataEmissaoBi < dataNascimento) {
    return 'A data de emissão do B.I. não pode ser anterior à data de nascimento.';
  }
  return null;
}

const citizenSchema = z.object({
  nomeCompleto: z.string().trim().min(3, 'Indique o nome completo.').max(140),
  biNumero: z
    .string()
    .trim()
    .transform((v) => normalizeBi(v))
    .refine((v) => isValidBi(v), {
      message:
        'Formato de B.I. inválido. Use 9 dígitos + 2 letras + 3 dígitos (ex.: 000169231LA035).',
    }),
  dataEmissaoBi: z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'Data de emissão inválida.'),
  dataNascimento: z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'Data de nascimento inválida.'),
  provinciaNascimento: z.string().trim().min(2, 'Selecione a província de nascimento.').max(60),
  naturalidade: z.string().trim().min(2, 'Indique a naturalidade.').max(80),
  residencia: z.string().trim().min(3, 'Indique a residência (bairro/rua/casa).').max(220),
  municipioId: z.coerce.number().int().positive('Selecione o município de residência.'),
  consentimento: z.boolean().refine((v) => v === true, {
    message: 'É obrigatório confirmar o consentimento do cidadão (Lei n.º 22/11).',
  }),
});

interface CitizenQueryFilters {
  search?: string;
  municipioId?: number;
  provincia?: string;
  dataEmissaoInicio?: string;
  dataEmissaoFim?: string;
  idadeMin?: number;
  idadeMax?: number;
  incluirArquivados?: boolean;
}

function parseCitizenFilters(query: Request['query']): CitizenQueryFilters {
  const num = (v: unknown): number | undefined => {
    if (typeof v !== 'string' || !v.trim()) return undefined;
    const n = Number(v);
    return Number.isFinite(n) ? n : undefined;
  };
  const str = (v: unknown): string | undefined => {
    if (typeof v !== 'string') return undefined;
    const t = v.trim();
    return t.length > 0 ? t : undefined;
  };
  return {
    search: str(query['search']),
    municipioId: num(query['municipioId']),
    provincia: str(query['provincia']),
    dataEmissaoInicio: str(query['dataEmissaoInicio']),
    dataEmissaoFim: str(query['dataEmissaoFim']),
    idadeMin: num(query['idadeMin']),
    idadeMax: num(query['idadeMax']),
    incluirArquivados: query['incluirArquivados'] === 'true',
  };
}

async function queryCitizensScoped(
  profile: NonNullable<AuthRequest['profile']>,
  filters: CitizenQueryFilters
): Promise<CidadaoDTO[]> {
  const conditions = [];

  // Role-based access scope (mirrors RLS policies)
  if (profile.role === 'coordenador') {
    if (!profile.municipioId) return [];
    conditions.push(eq(cidadaos.municipioId, profile.municipioId));
  } else if (profile.role === 'operador') {
    conditions.push(eq(cidadaos.createdBy, profile.id));
  }

  if (!(filters.incluirArquivados && profile.role === 'administrador')) {
    conditions.push(eq(cidadaos.arquivado, false));
  }

  if (filters.municipioId) {
    conditions.push(eq(cidadaos.municipioId, filters.municipioId));
  }
  if (filters.provincia) {
    conditions.push(eq(cidadaos.provinciaResidencia, filters.provincia));
  }
  if (filters.dataEmissaoInicio && /^\d{4}-\d{2}-\d{2}$/.test(filters.dataEmissaoInicio)) {
    conditions.push(gte(cidadaos.dataEmissaoBi, filters.dataEmissaoInicio));
  }
  if (filters.dataEmissaoFim && /^\d{4}-\d{2}-\d{2}$/.test(filters.dataEmissaoFim)) {
    conditions.push(lte(cidadaos.dataEmissaoBi, filters.dataEmissaoFim));
  }
  if (filters.search) {
    const pattern = `%${filters.search}%`;
    conditions.push(
      or(ilike(cidadaos.nomeCompleto, pattern), ilike(cidadaos.biNumero, pattern))
    );
  }

  const rows = await db
    .select({
      id: cidadaos.id,
      nomeCompleto: cidadaos.nomeCompleto,
      biNumero: cidadaos.biNumero,
      dataEmissaoBi: cidadaos.dataEmissaoBi,
      dataNascimento: cidadaos.dataNascimento,
      provinciaNascimento: cidadaos.provinciaNascimento,
      naturalidade: cidadaos.naturalidade,
      residencia: cidadaos.residencia,
      municipioId: cidadaos.municipioId,
      municipioNome: municipios.nome,
      provinciaResidencia: cidadaos.provinciaResidencia,
      consentimento: cidadaos.consentimento,
      consentimentoData: cidadaos.consentimentoData,
      arquivado: cidadaos.arquivado,
      arquivadoEm: cidadaos.arquivadoEm,
      createdBy: cidadaos.createdBy,
      createdByNome: profiles.nome,
      createdAt: cidadaos.createdAt,
      updatedAt: cidadaos.updatedAt,
    })
    .from(cidadaos)
    .innerJoin(municipios, eq(cidadaos.municipioId, municipios.id))
    .leftJoin(profiles, eq(cidadaos.createdBy, profiles.id))
    .where(conditions.length > 0 ? and(...conditions) : undefined)
    .orderBy(asc(cidadaos.nomeCompleto));

  let result: CidadaoDTO[] = rows.map((r) => ({
    ...r,
    dataEmissaoBi: String(r.dataEmissaoBi),
    dataNascimento: String(r.dataNascimento),
    idade: calculateAge(String(r.dataNascimento)) ?? 0,
    consentimentoData: r.consentimentoData.toISOString(),
    arquivadoEm: r.arquivadoEm ? r.arquivadoEm.toISOString() : null,
    createdAt: r.createdAt.toISOString(),
    updatedAt: r.updatedAt.toISOString(),
  }));

  if (filters.idadeMin !== undefined) {
    result = result.filter((c) => c.idade >= filters.idadeMin!);
  }
  if (filters.idadeMax !== undefined) {
    result = result.filter((c) => c.idade <= filters.idadeMax!);
  }

  return result;
}

function groupByMunicipio(citizens: CidadaoDTO[]): SheetGroup[] {
  const map = new Map<string, SheetGroup>();
  for (const c of citizens) {
    const key = `${c.municipioId}`;
    let group = map.get(key);
    if (!group) {
      group = {
        municipioNome: c.municipioNome,
        provincia: c.provinciaResidencia,
        cidadaos: [],
      };
      map.set(key, group);
    }
    group.cidadaos.push(c);
  }
  return Array.from(map.values()).sort((a, b) =>
    a.municipioNome.localeCompare(b.municipioNome, 'pt', { sensitivity: 'base' })
  );
}

// ---------- Public Endpoints (NO citizen data ever exposed) ----------
app.get('/api/health', (_req, res) => {
  res.json({ ok: true });
});

app.get('/api/config/public', async (_req, res) => {
  try {
    const customLogo = await getConfigValue('logo_data_uri');
    const tituloLinha1 = (await getConfigValue('titulo_linha_1')) ?? DEFAULT_TITULO_1;
    const tituloLinha2 = (await getConfigValue('titulo_linha_2')) ?? DEFAULT_TITULO_2;
    res.json({
      logoUrl: customLogo ?? DEFAULT_LOGO_URL,
      tituloLinha1,
      tituloLinha2,
    });
  } catch (err) {
    console.error('Public config fetch error:', err);
    res.json({
      logoUrl: DEFAULT_LOGO_URL,
      tituloLinha1: DEFAULT_TITULO_1,
      tituloLinha2: DEFAULT_TITULO_2,
    });
  }
});

app.get('/api/municipios/public', async (_req, res) => {
  try {
    await ensureSeeded();
    const rows = await db
      .select({
        id: municipios.id,
        nome: municipios.nome,
        provincia: municipios.provincia,
        ativo: municipios.ativo,
      })
      .from(municipios)
      .where(eq(municipios.ativo, true))
      .orderBy(asc(municipios.provincia), asc(municipios.nome));
    res.json({ municipios: rows });
  } catch (err) {
    console.error('Public municipios error:', err);
    res.status(500).json({ error: 'Não foi possível carregar os municípios.' });
  }
});

// ---------- Public Auth Endpoints (Email + Password) ----------
const authAttempts = new Map<string, { count: number; resetAt: number }>();
function checkAuthRateLimit(key: string, max = 15, windowMs = 15 * 60 * 1000): boolean {
  const now = Date.now();
  const entry = authAttempts.get(key);
  if (!entry || entry.resetAt <= now) {
    authAttempts.set(key, { count: 1, resetAt: now + windowMs });
    return true;
  }
  if (entry.count >= max) return false;
  entry.count += 1;
  return true;
}

const registerAuthSchema = z.object({
  nome: z.string().trim().min(3, 'Indique o seu nome completo.').max(120),
  email: z.string().trim().toLowerCase().email('Indique um email válido.').max(160),
  telefone: z.string().trim().min(6, 'Indique o seu telefone de contacto.').max(30),
  municipioId: z.coerce.number().int().positive('Selecione o seu município.'),
  password: z
    .string()
    .min(8, 'A palavra-passe deve ter pelo menos 8 caracteres.')
    .max(128),
});

const loginAuthSchema = z.object({
  email: z.string().trim().toLowerCase().email('Indique um email válido.').max(160),
  password: z.string().min(1, 'Indique a palavra-passe.').max(128),
});

app.post('/api/auth/register', async (req: Request, res: Response) => {
  try {
    await ensureSeeded();
    const rateKey = `reg:${req.ip ?? 'unknown'}`;
    if (!checkAuthRateLimit(rateKey, 20, 15 * 60 * 1000)) {
      res.status(429).json({
        error: 'Muitas tentativas de registo. Aguarde alguns minutos e tente novamente.',
      });
      return;
    }

    const parsed = registerAuthSchema.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
      return;
    }
    const { nome, email, telefone, municipioId, password } = parsed.data;

    const mun = await db
      .select({ id: municipios.id })
      .from(municipios)
      .where(eq(municipios.id, municipioId))
      .limit(1);
    if (!mun[0]) {
      res.status(400).json({ error: 'Município selecionado não existe.' });
      return;
    }

    const existing = await db
      .select({ id: profiles.id })
      .from(profiles)
      .where(eq(profiles.email, email))
      .limit(1);
    if (existing[0]) {
      res.status(409).json({ error: 'Já existe uma conta registada com este email.' });
      return;
    }

    const passwordHash = hashPassword(password);
    const uid = `local:${crypto.randomUUID()}`;
    const inserted = await db
      .insert(profiles)
      .values({
        uid,
        email,
        passwordHash,
        nome,
        telefone,
        municipioId,
        role: 'operador',
        status: 'pendente',
        registoCompleto: true,
      })
      .returning({
        id: profiles.id,
        email: profiles.email,
        nome: profiles.nome,
        status: profiles.status,
      });

    await logAudit({
      email,
      role: 'operador',
      acao: 'REGISTO_MEMBRO',
      entidade: 'profiles',
      entidadeId: inserted[0]?.id ?? null,
      detalhes: { nome, telefone, municipioId, status: 'pendente' },
    });

    res.status(201).json({
      ok: true,
      message:
        'Registo submetido com sucesso. A sua conta está pendente de aprovação pelo administrador.',
    });
  } catch (err: unknown) {
    const code =
      (err as { code?: string; cause?: { code?: string } })?.code ??
      (err as { cause?: { code?: string } })?.cause?.code;
    if (code === '23505') {
      res.status(409).json({ error: 'Já existe uma conta registada com este email.' });
      return;
    }
    console.error('POST /api/auth/register failed:', err);
    res.status(500).json({ error: 'Não foi possível concluir o registo.' });
  }
});

app.post('/api/auth/login', async (req: Request, res: Response) => {
  try {
    await ensureSeeded();
    const parsed = loginAuthSchema.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
      return;
    }
    const { email, password } = parsed.data;

    const rateKey = `login:${req.ip ?? 'unknown'}:${email}`;
    if (!checkAuthRateLimit(rateKey, 15, 15 * 60 * 1000)) {
      res.status(429).json({
        error: 'Demasiadas tentativas de acesso. Aguarde alguns minutos.',
      });
      return;
    }

    const rows = await db
      .select({
        id: profiles.id,
        uid: profiles.uid,
        email: profiles.email,
        passwordHash: profiles.passwordHash,
        nome: profiles.nome,
        telefone: profiles.telefone,
        municipioId: profiles.municipioId,
        role: profiles.role,
        status: profiles.status,
        registoCompleto: profiles.registoCompleto,
        createdAt: profiles.createdAt,
        updatedAt: profiles.updatedAt,
      })
      .from(profiles)
      .where(eq(profiles.email, email))
      .limit(1);

    const user = rows[0];
    if (!user || !verifyPassword(password, user.passwordHash)) {
      res.status(401).json({ error: 'Email ou palavra-passe incorretos.' });
      return;
    }

    // Clear failed-attempt bucket on valid password
    authAttempts.delete(rateKey);

    if (user.status === 'rejeitado') {
      res.status(403).json({
        code: 'REJEITADO',
        error: 'O seu pedido de acesso não foi aprovado pelo administrador.',
      });
      return;
    }

    if (user.status === 'pendente') {
      res.status(403).json({
        code: 'PENDENTE',
        error:
          'A sua conta ainda aguarda aprovação pelo administrador. Assim que for aceite, poderá entrar.',
      });
      return;
    }

    // Create revocable DB-backed bearer session (7 days)
    const token = generateSessionToken();
    const tokenHash = hashSessionToken(token);
    const expiresAt = new Date(Date.now() + 7 * 24 * 60 * 60 * 1000);
    await db.insert(sessions).values({
      tokenHash,
      userId: user.id,
      expiresAt,
    });

    let municipioNome: string | null = null;
    let municipioProvincia: string | null = null;
    if (user.municipioId) {
      const m = await db
        .select({ nome: municipios.nome, provincia: municipios.provincia })
        .from(municipios)
        .where(eq(municipios.id, user.municipioId))
        .limit(1);
      municipioNome = m[0]?.nome ?? null;
      municipioProvincia = m[0]?.provincia ?? null;
    }

    await logAudit({
      profile: {
        id: user.id,
        uid: user.uid,
        email: user.email,
        nome: user.nome,
        telefone: user.telefone,
        municipioId: user.municipioId,
        role: user.role as 'administrador' | 'coordenador' | 'operador',
        status: user.status as 'pendente' | 'aprovado' | 'rejeitado',
        registoCompleto: user.registoCompleto,
        createdAt: user.createdAt,
        updatedAt: user.updatedAt,
      },
      acao: 'LOGIN',
      entidade: 'profiles',
      entidadeId: user.id,
    });

    res.json({
      token,
      profile: {
        id: user.id,
        uid: user.uid,
        email: user.email,
        nome: user.nome,
        telefone: user.telefone,
        municipioId: user.municipioId,
        municipioNome,
        municipioProvincia,
        role: user.role,
        status: user.status,
        registoCompleto: user.registoCompleto,
        createdAt: user.createdAt.toISOString(),
      },
    });
  } catch (err) {
    console.error('POST /api/auth/login failed:', err);
    res.status(500).json({ error: 'Erro ao iniciar sessão.' });
  }
});

app.post('/api/auth/logout', async (req: Request, res: Response) => {
  try {
    const authHeader = req.headers.authorization;
    if (authHeader && authHeader.startsWith('Bearer ')) {
      const token = authHeader.slice('Bearer '.length).trim();
      if (token) {
        const tokenHash = hashSessionToken(token);
        await db.delete(sessions).where(eq(sessions.tokenHash, tokenHash));
      }
    }
    res.json({ ok: true });
  } catch (err) {
    console.error('POST /api/auth/logout failed:', err);
    res.status(500).json({ error: 'Erro ao terminar sessão.' });
  }
});

// ---------- Authenticated Profile Endpoints ----------
app.get('/api/me', requireAuth, async (req: AuthRequest, res: Response) => {
  try {
    await ensureSeeded();
    const p = req.profile!;
    let municipioNome: string | null = null;
    let municipioProvincia: string | null = null;
    if (p.municipioId) {
      const m = await db
        .select({ nome: municipios.nome, provincia: municipios.provincia })
        .from(municipios)
        .where(eq(municipios.id, p.municipioId))
        .limit(1);
      municipioNome = m[0]?.nome ?? null;
      municipioProvincia = m[0]?.provincia ?? null;
    }
    res.json({
      profile: {
        ...p,
        municipioNome,
        municipioProvincia,
        createdAt: p.createdAt.toISOString(),
      },
    });
  } catch (err) {
    console.error('GET /api/me failed:', err);
    res.status(500).json({ error: 'Erro ao carregar o perfil.' });
  }
});

const registoSchema = z.object({
  nome: z.string().trim().min(3, 'Indique o seu nome completo.').max(120),
  telefone: z.string().trim().min(6, 'Indique o seu telefone de contacto.').max(30),
  municipioId: z.coerce.number().int().positive('Selecione o seu município.'),
});

app.put('/api/me/registo', requireAuth, async (req: AuthRequest, res: Response) => {
  try {
    await ensureSeeded();
    const parsed = registoSchema.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
      return;
    }
    const { nome, telefone, municipioId } = parsed.data;
    const mun = await db
      .select({ id: municipios.id })
      .from(municipios)
      .where(eq(municipios.id, municipioId))
      .limit(1);
    if (!mun[0]) {
      res.status(400).json({ error: 'Município selecionado não existe.' });
      return;
    }

    const updated = await db
      .update(profiles)
      .set({
        nome,
        telefone,
        municipioId,
        registoCompleto: true,
        updatedAt: new Date(),
      })
      .where(eq(profiles.id, req.profile!.id))
      .returning({
        id: profiles.id,
        uid: profiles.uid,
        email: profiles.email,
        nome: profiles.nome,
        telefone: profiles.telefone,
        municipioId: profiles.municipioId,
        role: profiles.role,
        status: profiles.status,
        registoCompleto: profiles.registoCompleto,
        createdAt: profiles.createdAt,
      });

    await logAudit({
      profile: req.profile!,
      acao: 'REGISTO_MEMBRO',
      entidade: 'profiles',
      entidadeId: req.profile!.id,
      detalhes: { nome, telefone, municipioId },
    });

    res.json({ profile: updated[0] });
  } catch (err) {
    console.error('PUT /api/me/registo failed:', err);
    res.status(500).json({ error: 'Erro ao guardar o registo de membro.' });
  }
});

// ---------- Municipalities ----------
app.get(
  '/api/municipios',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const all = await db
        .select()
        .from(municipios)
        .where(eq(municipios.ativo, true))
        .orderBy(asc(municipios.provincia), asc(municipios.nome));
      const citizens = await queryCitizensScoped(req.profile!, {
        incluirArquivados: false,
      });
      const counts = new Map<number, number>();
      for (const c of citizens) {
        counts.set(c.municipioId, (counts.get(c.municipioId) ?? 0) + 1);
      }
      res.json({
        municipios: all.map((m) => ({
          id: m.id,
          nome: m.nome,
          provincia: m.provincia,
          ativo: m.ativo,
          totalCidadaos: counts.get(m.id) ?? 0,
        })),
      });
    } catch (err) {
      console.error('GET /api/municipios failed:', err);
      res.status(500).json({ error: 'Erro ao carregar municípios.' });
    }
  }
);

const municipioCreateSchema = z.object({
  nome: z.string().trim().min(2, 'Indique o nome do município.').max(80),
  provincia: z.string().trim().min(2, 'Indique a província.').max(60),
});

app.post(
  '/api/municipios',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const parsed = municipioCreateSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
        return;
      }
      const { nome, provincia } = parsed.data;
      const existingMuns = await db
        .select({ id: municipios.id, nome: municipios.nome, provincia: municipios.provincia })
        .from(municipios)
        .where(eq(municipios.provincia, provincia));
      const targetNorm = normalizeIdentityText(nome);
      const dupMun = existingMuns.find((m) => normalizeIdentityText(m.nome) === targetNorm);
      if (dupMun) {
        res.status(409).json({
          error: `Registo rejeitado: o município "${dupMun.nome}" já existe na província de ${provincia}.`,
        });
        return;
      }

      const inserted = await db
        .insert(municipios)
        .values({ nome, provincia, ativo: true })
        .returning();

      await logAudit({
        profile: req.profile!,
        acao: 'CRIAR_MUNICIPIO',
        entidade: 'municipios',
        entidadeId: inserted[0].id,
        detalhes: { nome, provincia },
      });

      res.status(201).json({ municipio: inserted[0] });
    } catch (err: unknown) {
      const code = (err as { code?: string; cause?: { code?: string } })?.code
        ?? (err as { cause?: { code?: string } })?.cause?.code;
      if (code === '23505') {
        res.status(409).json({ error: 'Este município já existe nesta província.' });
        return;
      }
      console.error('POST /api/municipios failed:', err);
      res.status(500).json({ error: 'Erro ao criar município.' });
    }
  }
);

// ---------- Dashboard Stats ----------
app.get(
  '/api/stats',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const profile = req.profile!;
      const citizens = await queryCitizensScoped(profile, { incluirArquivados: false });

      let totalArquivados = 0;
      let pendentesAprovacao = 0;
      if (profile.role === 'administrador') {
        const arq = await db
          .select({ count: sql<number>`count(*)::int` })
          .from(cidadaos)
          .where(eq(cidadaos.arquivado, true));
        totalArquivados = arq[0]?.count ?? 0;

        const pend = await db
          .select({ count: sql<number>`count(*)::int` })
          .from(profiles)
          .where(eq(profiles.status, 'pendente'));
        pendentesAprovacao = pend[0]?.count ?? 0;
      }

      const munMap = new Map<
        number,
        { municipioId: number; nome: string; provincia: string; total: number }
      >();
      const provMap = new Map<
        string,
        { provincia: string; total: number; municipiosSet: Set<number> }
      >();

      for (const c of citizens) {
        const existingM = munMap.get(c.municipioId);
        if (existingM) {
          existingM.total += 1;
        } else {
          munMap.set(c.municipioId, {
            municipioId: c.municipioId,
            nome: c.municipioNome,
            provincia: c.provinciaResidencia,
            total: 1,
          });
        }

        const existingP = provMap.get(c.provinciaResidencia);
        if (existingP) {
          existingP.total += 1;
          existingP.municipiosSet.add(c.municipioId);
        } else {
          provMap.set(c.provinciaResidencia, {
            provincia: c.provinciaResidencia,
            total: 1,
            municipiosSet: new Set([c.municipioId]),
          });
        }
      }

      const now = new Date();
      const todayStr = now.toISOString().slice(0, 10);
      const sevenDaysAgo = new Date(now.getTime() - 7 * 24 * 3600 * 1000);
      const monthPrefix = todayStr.slice(0, 7);

      let registosHoje = 0;
      let registosUltimos7Dias = 0;
      let registosMesAtual = 0;
      for (const c of citizens) {
        const createdIso = c.createdAt.slice(0, 10);
        const createdDt = new Date(c.createdAt);
        if (createdIso === todayStr) registosHoje++;
        if (!Number.isNaN(createdDt.getTime()) && createdDt >= sevenDaysAgo) {
          registosUltimos7Dias++;
        }
        if (createdIso.startsWith(monthPrefix)) registosMesAtual++;
      }

      const ultimosRegistos = [...citizens]
        .sort((a, b) => b.createdAt.localeCompare(a.createdAt))
        .slice(0, 6)
        .map((c) => ({
          id: c.id,
          nomeCompleto: c.nomeCompleto,
          biNumero: c.biNumero,
          municipioNome: c.municipioNome,
          provinciaResidencia: c.provinciaResidencia,
          createdByNome: c.createdByNome ?? 'Carga inicial / Sistema',
          createdAt: c.createdAt,
        }));

      res.json({
        stats: {
          totalGeral: citizens.length,
          registosHoje,
          registosUltimos7Dias,
          registosMesAtual,
          totalArquivados,
          totalMunicipiosComRegistos: munMap.size,
          totalProvinciasComRegistos: provMap.size,
          pendentesAprovacao,
          porMunicipio: Array.from(munMap.values()).sort(
            (a, b) => b.total - a.total || a.nome.localeCompare(b.nome, 'pt')
          ),
          porProvincia: Array.from(provMap.values())
            .map((p) => ({
              provincia: p.provincia,
              total: p.total,
              municipios: p.municipiosSet.size,
            }))
            .sort((a, b) => b.total - a.total || a.provincia.localeCompare(b.provincia, 'pt')),
          ultimosRegistos,
        },
      });
    } catch (err) {
      console.error('GET /api/stats failed:', err);
      res.status(500).json({ error: 'Erro ao calcular estatísticas.' });
    }
  }
);

// ---------- Citizens CRUD ----------
app.get(
  '/api/cidadaos/check-bi',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      const raw = typeof req.query['bi'] === 'string' ? req.query['bi'] : '';
      const excludeId =
        typeof req.query['excludeId'] === 'string' ? Number(req.query['excludeId']) : NaN;
      const bi = normalizeBi(raw);
      if (!isValidBi(bi)) {
        res.json({ valid: false, exists: false });
        return;
      }
      const rows = await db
        .select({
          id: cidadaos.id,
          nomeCompleto: cidadaos.nomeCompleto,
          arquivado: cidadaos.arquivado,
        })
        .from(cidadaos)
        .where(eq(cidadaos.biNumero, bi))
        .limit(1);

      const hit = rows[0];
      if (!hit || (Number.isFinite(excludeId) && hit.id === excludeId)) {
        res.json({ valid: true, exists: false });
        return;
      }
      res.json({
        valid: true,
        exists: true,
        nomeCompleto: hit.nomeCompleto,
        arquivado: hit.arquivado,
      });
    } catch (err) {
      console.error('BI check failed:', err);
      res.status(500).json({ error: 'Erro ao validar o número de B.I.' });
    }
  }
);

app.get(
  '/api/cidadaos',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const filters = parseCitizenFilters(req.query);
      const list = await queryCitizensScoped(req.profile!, filters);
      res.json({ cidadaos: list });
    } catch (err) {
      console.error('GET /api/cidadaos failed:', err);
      res.status(500).json({ error: 'Erro ao pesquisar cidadãos.' });
    }
  }
);

app.get(
  '/api/cidadaos/:id',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const list = await queryCitizensScoped(req.profile!, {
        incluirArquivados: req.profile!.role === 'administrador',
      });
      const hit = list.find((c) => c.id === id);
      if (!hit) {
        res.status(404).json({ error: 'Registo não encontrado ou sem permissão.' });
        return;
      }
      await logAudit({
        profile: req.profile!,
        acao: 'VER',
        entidade: 'cidadaos',
        entidadeId: hit.id,
        detalhes: { biNumero: hit.biNumero },
      });
      res.json({ cidadao: hit });
    } catch (err) {
      console.error('GET /api/cidadaos/:id failed:', err);
      res.status(500).json({ error: 'Erro ao carregar registo.' });
    }
  }
);

app.post(
  '/api/cidadaos',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const parsed = citizenSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
        return;
      }
      const data = parsed.data;
      const profile = req.profile!;

      // Coordinators can only register in their assigned municipality
      if (
        profile.role === 'coordenador' &&
        profile.municipioId &&
        data.municipioId !== profile.municipioId
      ) {
        res.status(403).json({
          error: 'Um coordenador municipal só pode registar cidadãos no seu município.',
        });
        return;
      }

      const dateErr = validateCitizenDates(data.dataNascimento, data.dataEmissaoBi);
      if (dateErr) {
        res.status(400).json({ error: dateErr });
        return;
      }

      const munRows = await db
        .select()
        .from(municipios)
        .where(eq(municipios.id, data.municipioId))
        .limit(1);
      const mun = munRows[0];
      if (!mun) {
        res.status(400).json({ error: 'Município de residência inválido.' });
        return;
      }

      // Check duplicate BI (active or archived)
      const dup = await db
        .select({
          id: cidadaos.id,
          nomeCompleto: cidadaos.nomeCompleto,
          arquivado: cidadaos.arquivado,
        })
        .from(cidadaos)
        .where(eq(cidadaos.biNumero, data.biNumero))
        .limit(1);
      if (dup[0]) {
        res.status(409).json({
          error: `Registo rejeitado: o B.I. ${data.biNumero} já está registado em nome de ${dup[0].nomeCompleto}${dup[0].arquivado ? ' (registo arquivado)' : ''}.`,
        });
        return;
      }

      // Secondary duplicate check: same full name + birth date (prevents double entry with BI typo)
      const sameDobRows = await db
        .select({
          id: cidadaos.id,
          nomeCompleto: cidadaos.nomeCompleto,
          biNumero: cidadaos.biNumero,
          arquivado: cidadaos.arquivado,
        })
        .from(cidadaos)
        .where(eq(cidadaos.dataNascimento, data.dataNascimento));
      const nameNorm = normalizeIdentityText(data.nomeCompleto);
      const dupIdentity = sameDobRows.find(
        (r) => normalizeIdentityText(r.nomeCompleto) === nameNorm
      );
      if (dupIdentity) {
        res.status(409).json({
          error: `Registo rejeitado: já existe um cidadão com o mesmo nome completo e data de nascimento (${dupIdentity.nomeCompleto}, B.I. ${dupIdentity.biNumero}${dupIdentity.arquivado ? ' - arquivado' : ''}).`,
        });
        return;
      }

      const now = new Date();
      const inserted = await db
        .insert(cidadaos)
        .values({
          nomeCompleto: data.nomeCompleto,
          biNumero: data.biNumero,
          dataEmissaoBi: data.dataEmissaoBi,
          dataNascimento: data.dataNascimento,
          provinciaNascimento: data.provinciaNascimento,
          naturalidade: data.naturalidade,
          residencia: data.residencia,
          municipioId: mun.id,
          provinciaResidencia: mun.provincia,
          consentimento: true,
          consentimentoData: now,
          arquivado: false,
          createdBy: profile.id,
          updatedBy: profile.id,
          createdAt: now,
          updatedAt: now,
        })
        .returning();

      await logAudit({
        profile,
        acao: 'CRIAR',
        entidade: 'cidadaos',
        entidadeId: inserted[0].id,
        detalhes: {
          nomeCompleto: data.nomeCompleto,
          biNumero: data.biNumero,
          municipio: mun.nome,
          consentimentoData: now.toISOString(),
        },
      });

      res.status(201).json({ id: inserted[0].id });
    } catch (err: unknown) {
      const code =
        (err as { code?: string; cause?: { code?: string } })?.code ??
        (err as { cause?: { code?: string } })?.cause?.code;
      if (code === '23505') {
        res.status(409).json({
          error: 'Registo rejeitado: este número de B.I. já se encontra registado no sistema.',
        });
        return;
      }
      console.error('POST /api/cidadaos failed:', err);
      res.status(500).json({ error: 'Erro ao gravar cidadão.' });
    }
  }
);

app.put(
  '/api/cidadaos/:id',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const existingRows = await db
        .select()
        .from(cidadaos)
        .where(eq(cidadaos.id, id))
        .limit(1);
      const existing = existingRows[0];
      if (!existing) {
        res.status(404).json({ error: 'Registo não encontrado.' });
        return;
      }

      const profile = req.profile!;
      if (
        profile.role === 'coordenador' &&
        existing.municipioId !== profile.municipioId
      ) {
        res.status(403).json({ error: 'Sem permissão para editar este registo.' });
        return;
      }
      if (profile.role === 'operador' && existing.createdBy !== profile.id) {
        res.status(403).json({ error: 'Só pode editar registos lançados por si.' });
        return;
      }

      const parsed = citizenSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
        return;
      }
      const data = parsed.data;

      if (
        profile.role === 'coordenador' &&
        profile.municipioId &&
        data.municipioId !== profile.municipioId
      ) {
        res.status(403).json({
          error: 'Um coordenador municipal só pode manter registos no seu município.',
        });
        return;
      }

      const dateErr = validateCitizenDates(data.dataNascimento, data.dataEmissaoBi);
      if (dateErr) {
        res.status(400).json({ error: dateErr });
        return;
      }

      const munRows = await db
        .select()
        .from(municipios)
        .where(eq(municipios.id, data.municipioId))
        .limit(1);
      const mun = munRows[0];
      if (!mun) {
        res.status(400).json({ error: 'Município inválido.' });
        return;
      }

      const dup = await db
        .select({
          id: cidadaos.id,
          nomeCompleto: cidadaos.nomeCompleto,
          arquivado: cidadaos.arquivado,
        })
        .from(cidadaos)
        .where(eq(cidadaos.biNumero, data.biNumero))
        .limit(1);
      if (dup[0] && dup[0].id !== id) {
        res.status(409).json({
          error: `Atualização rejeitada: o B.I. ${data.biNumero} já está registado em nome de ${dup[0].nomeCompleto}${dup[0].arquivado ? ' (registo arquivado)' : ''}.`,
        });
        return;
      }

      // Secondary duplicate check on edit: same full name + birth date
      const sameDobEditRows = await db
        .select({
          id: cidadaos.id,
          nomeCompleto: cidadaos.nomeCompleto,
          biNumero: cidadaos.biNumero,
          arquivado: cidadaos.arquivado,
        })
        .from(cidadaos)
        .where(eq(cidadaos.dataNascimento, data.dataNascimento));
      const editNameNorm = normalizeIdentityText(data.nomeCompleto);
      const dupEditIdentity = sameDobEditRows.find(
        (r) => r.id !== id && normalizeIdentityText(r.nomeCompleto) === editNameNorm
      );
      if (dupEditIdentity) {
        res.status(409).json({
          error: `Atualização rejeitada: já existe outro cidadão com o mesmo nome completo e data de nascimento (${dupEditIdentity.nomeCompleto}, B.I. ${dupEditIdentity.biNumero}${dupEditIdentity.arquivado ? ' - arquivado' : ''}).`,
        });
        return;
      }

      await db
        .update(cidadaos)
        .set({
          nomeCompleto: data.nomeCompleto,
          biNumero: data.biNumero,
          dataEmissaoBi: data.dataEmissaoBi,
          dataNascimento: data.dataNascimento,
          provinciaNascimento: data.provinciaNascimento,
          naturalidade: data.naturalidade,
          residencia: data.residencia,
          municipioId: mun.id,
          provinciaResidencia: mun.provincia,
          updatedBy: profile.id,
          updatedAt: new Date(),
        })
        .where(eq(cidadaos.id, id));

      await logAudit({
        profile,
        acao: 'EDITAR',
        entidade: 'cidadaos',
        entidadeId: id,
        detalhes: { biNumero: data.biNumero, municipio: mun.nome },
      });

      res.json({ ok: true });
    } catch (err: unknown) {
      const code =
        (err as { code?: string; cause?: { code?: string } })?.code ??
        (err as { cause?: { code?: string } })?.cause?.code;
      if (code === '23505') {
        res.status(409).json({
          error: 'Atualização rejeitada: este número de B.I. já se encontra registado noutro cidadão.',
        });
        return;
      }
      console.error('PUT /api/cidadaos/:id failed:', err);
      res.status(500).json({ error: 'Erro ao atualizar registo.' });
    }
  }
);

app.post(
  '/api/cidadaos/:id/arquivar',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const existingRows = await db
        .select()
        .from(cidadaos)
        .where(eq(cidadaos.id, id))
        .limit(1);
      const existing = existingRows[0];
      if (!existing) {
        res.status(404).json({ error: 'Registo não encontrado.' });
        return;
      }
      const profile = req.profile!;
      if (profile.role === 'coordenador' && existing.municipioId !== profile.municipioId) {
        res.status(403).json({ error: 'Sem permissão para arquivar este registo.' });
        return;
      }
      if (profile.role === 'operador' && existing.createdBy !== profile.id) {
        res.status(403).json({ error: 'Só pode arquivar registos lançados por si.' });
        return;
      }

      await db
        .update(cidadaos)
        .set({
          arquivado: true,
          arquivadoEm: new Date(),
          arquivadoPor: profile.id,
          updatedBy: profile.id,
          updatedAt: new Date(),
        })
        .where(eq(cidadaos.id, id));

      await logAudit({
        profile,
        acao: 'ARQUIVAR',
        entidade: 'cidadaos',
        entidadeId: id,
        detalhes: { biNumero: existing.biNumero, nomeCompleto: existing.nomeCompleto },
      });

      res.json({ ok: true });
    } catch (err) {
      console.error('Archive failed:', err);
      res.status(500).json({ error: 'Erro ao arquivar registo.' });
    }
  }
);

app.post(
  '/api/cidadaos/:id/restaurar',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const updated = await db
        .update(cidadaos)
        .set({
          arquivado: false,
          arquivadoEm: null,
          arquivadoPor: null,
          updatedBy: req.profile!.id,
          updatedAt: new Date(),
        })
        .where(eq(cidadaos.id, id))
        .returning({ id: cidadaos.id, biNumero: cidadaos.biNumero });

      if (!updated[0]) {
        res.status(404).json({ error: 'Registo não encontrado.' });
        return;
      }
      await logAudit({
        profile: req.profile!,
        acao: 'RESTAURAR',
        entidade: 'cidadaos',
        entidadeId: id,
        detalhes: { biNumero: updated[0].biNumero },
      });
      res.json({ ok: true });
    } catch (err) {
      console.error('Restore failed:', err);
      res.status(500).json({ error: 'Erro ao restaurar registo.' });
    }
  }
);

app.delete(
  '/api/cidadaos/:id',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const deleted = await db
        .delete(cidadaos)
        .where(eq(cidadaos.id, id))
        .returning({ id: cidadaos.id, biNumero: cidadaos.biNumero });

      if (!deleted[0]) {
        res.status(404).json({ error: 'Registo não encontrado.' });
        return;
      }
      await logAudit({
        profile: req.profile!,
        acao: 'ELIMINAR_DEFINITIVO',
        entidade: 'cidadaos',
        entidadeId: id,
        detalhes: { biNumero: deleted[0].biNumero, motivo: 'Pedido de eliminação (Lei 22/11)' },
      });
      res.json({ ok: true });
    } catch (err) {
      console.error('Delete citizen failed:', err);
      res.status(500).json({ error: 'Erro ao eliminar registo.' });
    }
  }
);

// ---------- Excel Import (format matching official sheet image) ----------
app.get(
  '/api/import/template',
  requireAuth,
  requireApproved,
  async (_req: AuthRequest, res: Response) => {
    try {
      const buf = await generateImportTemplateExcel();
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="MODELO_IMPORTACAO_CHEGA_ANGOLA.xlsx"'
      );
      res.send(buf);
    } catch (err) {
      console.error('Template generation failed:', err);
      res.status(500).json({ error: 'Erro ao gerar modelo Excel.' });
    }
  }
);

const importPreviewSchema = z.object({
  base64Data: z.string().min(10, 'Ficheiro Excel inválido.').max(7_500_000, 'Ficheiro demasiado grande (máx. 5 MB).'),
  defaultMunicipioId: z.number().int().positive().nullable().optional(),
  defaultDataNascimento: z
    .string()
    .regex(/^\d{4}-\d{2}-\d{2}$/)
    .optional(),
  defaultNaturalidade: z.string().trim().max(80).optional(),
  defaultProvinciaNascimento: z.string().trim().max(60).optional(),
});

async function loadExistingCitizenMaps() {
  const rows = await db
    .select({
      biNumero: cidadaos.biNumero,
      nomeCompleto: cidadaos.nomeCompleto,
      dataNascimento: cidadaos.dataNascimento,
      arquivado: cidadaos.arquivado,
    })
    .from(cidadaos);
  const biMap = new Map<string, { nomeCompleto: string; biNumero: string; arquivado: boolean }>();
  const identityMap = new Map<
    string,
    { nomeCompleto: string; biNumero: string; arquivado: boolean }
  >();
  for (const r of rows) {
    const cleanBi = normalizeBi(r.biNumero);
    const entry = {
      nomeCompleto: r.nomeCompleto,
      biNumero: cleanBi,
      arquivado: r.arquivado,
    };
    biMap.set(cleanBi, entry);
    if (r.nomeCompleto && r.dataNascimento) {
      identityMap.set(`${normalizeIdentityText(r.nomeCompleto)}|${r.dataNascimento}`, entry);
    }
  }
  return { biMap, identityMap };
}

app.post(
  '/api/import/excel/preview',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const parsed = importPreviewSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
        return;
      }

      const rawB64 = parsed.data.base64Data.includes(',')
        ? parsed.data.base64Data.slice(parsed.data.base64Data.indexOf(',') + 1)
        : parsed.data.base64Data;
      const buffer = Buffer.from(rawB64, 'base64');
      if (buffer.length === 0 || buffer.length > 5 * 1024 * 1024) {
        res.status(400).json({ error: 'O ficheiro Excel deve ter até 5 MB.' });
        return;
      }
      // Verify ZIP magic bytes (PK\x03\x04) used by .xlsx files
      if (
        buffer.length < 4 ||
        buffer[0] !== 0x50 ||
        buffer[1] !== 0x4b
      ) {
        res.status(400).json({
          error: 'Formato inválido. Carregue apenas ficheiros Excel (.xlsx).',
        });
        return;
      }

      const [allMun, { biMap: existingBis, identityMap: existingIdentities }] =
        await Promise.all([
          db
            .select({
              id: municipios.id,
              nome: municipios.nome,
              provincia: municipios.provincia,
            })
            .from(municipios)
            .where(eq(municipios.ativo, true)),
          loadExistingCitizenMaps(),
        ]);

      const lockedMunicipioId =
        req.profile!.role === 'coordenador' ? req.profile!.municipioId : null;

      const preview = await parseExcelImport({
        buffer,
        municipios: allMun,
        existingBis,
        existingIdentities,
        defaultMunicipioId: parsed.data.defaultMunicipioId ?? null,
        defaultDataNascimento: parsed.data.defaultDataNascimento,
        defaultNaturalidade: parsed.data.defaultNaturalidade,
        defaultProvinciaNascimento: parsed.data.defaultProvinciaNascimento,
        lockedMunicipioId,
      });

      res.json({ preview });
    } catch (err) {
      console.error('Import preview failed:', err);
      res.status(400).json({
        error:
          err instanceof Error
            ? err.message
            : 'Não foi possível ler o ficheiro Excel.',
      });
    }
  }
);

const importConfirmSchema = importPreviewSchema.extend({
  consentimento: z.boolean().refine((v) => v === true, {
    message: 'É obrigatório confirmar o consentimento dos cidadãos (Lei n.º 22/11).',
  }),
});

app.post(
  '/api/import/excel/confirm',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const parsed = importConfirmSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Dados inválidos.' });
        return;
      }

      const rawB64 = parsed.data.base64Data.includes(',')
        ? parsed.data.base64Data.slice(parsed.data.base64Data.indexOf(',') + 1)
        : parsed.data.base64Data;
      const buffer = Buffer.from(rawB64, 'base64');
      if (buffer.length < 4 || buffer.length > 5 * 1024 * 1024 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
        res.status(400).json({ error: 'Ficheiro Excel (.xlsx) inválido.' });
        return;
      }

      const [allMun, { biMap: existingBis, identityMap: existingIdentities }] =
        await Promise.all([
          db
            .select({
              id: municipios.id,
              nome: municipios.nome,
              provincia: municipios.provincia,
            })
            .from(municipios)
            .where(eq(municipios.ativo, true)),
          loadExistingCitizenMaps(),
        ]);

      const profile = req.profile!;
      const lockedMunicipioId =
        profile.role === 'coordenador' ? profile.municipioId : null;

      const preview = await parseExcelImport({
        buffer,
        municipios: allMun,
        existingBis,
        existingIdentities,
        defaultMunicipioId: parsed.data.defaultMunicipioId ?? null,
        defaultDataNascimento: parsed.data.defaultDataNascimento,
        defaultNaturalidade: parsed.data.defaultNaturalidade,
        defaultProvinciaNascimento: parsed.data.defaultProvinciaNascimento,
        lockedMunicipioId,
      });

      const validRows = preview.linhas.filter((r) => r.valido && r.municipioId !== null);
      const now = new Date();
      let inseridos = 0;
      const ignoradosDuplicados: string[] = [];

      for (const r of validRows) {
        try {
          const out = await db
            .insert(cidadaos)
            .values({
              nomeCompleto: r.nomeCompleto,
              biNumero: r.biNumero,
              dataEmissaoBi: r.dataEmissaoBi,
              dataNascimento: r.dataNascimento,
              provinciaNascimento: r.provinciaNascimento,
              naturalidade: r.naturalidade,
              residencia: r.residencia,
              municipioId: r.municipioId!,
              provinciaResidencia: r.provinciaResidencia,
              consentimento: true,
              consentimentoData: now,
              arquivado: false,
              createdBy: profile.id,
              updatedBy: profile.id,
              createdAt: now,
              updatedAt: now,
            })
            .onConflictDoNothing()
            .returning({ id: cidadaos.id });
          if (out.length > 0) {
            inseridos++;
          } else {
            ignoradosDuplicados.push(r.biNumero);
          }
        } catch {
          ignoradosDuplicados.push(r.biNumero);
        }
      }

      await logAudit({
        profile,
        acao: 'IMPORTAR_EXCEL',
        entidade: 'cidadaos',
        detalhes: {
          folha: preview.folha,
          totalLidas: preview.totalLidas,
          inseridos,
          rejeitadas: preview.totalRejeitadas + ignoradosDuplicados.length,
        },
      });

      res.json({
        inseridos,
        rejeitadas: preview.totalRejeitadas + ignoradosDuplicados.length,
        totalLidas: preview.totalLidas,
      });
    } catch (err) {
      console.error('Import confirm failed:', err);
      res.status(500).json({ error: 'Erro ao importar dados do Excel.' });
    }
  }
);

// ---------- Relatórios (Admin & Coordinator) ----------
async function computeReportForRequest(req: AuthRequest) {
  await ensureSeeded();
  const filters = parseCitizenFilters(req.query);
  const citizens = await queryCitizensScoped(req.profile!, {
    ...filters,
    incluirArquivados: false,
  });

  let totalArquivados = 0;
  if (req.profile!.role === 'administrador') {
    const arq = await db
      .select({ count: sql<number>`count(*)::int` })
      .from(cidadaos)
      .where(eq(cidadaos.arquivado, true));
    totalArquivados = arq[0]?.count ?? 0;
  }

  const parts: string[] = [];
  if (filters.provincia) parts.push(`Província: ${filters.provincia}`);
  if (filters.municipioId) {
    const m = await db
      .select({ nome: municipios.nome })
      .from(municipios)
      .where(eq(municipios.id, filters.municipioId))
      .limit(1);
    parts.push(`Município: ${m[0]?.nome ?? filters.municipioId}`);
  }
  if (filters.dataEmissaoInicio) parts.push(`Emissão desde ${filters.dataEmissaoInicio}`);
  if (filters.dataEmissaoFim) parts.push(`Emissão até ${filters.dataEmissaoFim}`);
  if (filters.search) parts.push(`Pesquisa: "${filters.search}"`);
  const filtrosDescricao = parts.length > 0 ? parts.join(' | ') : 'Todos os registos autorizados';

  return buildRelatorio(citizens, { filtrosDescricao, totalArquivados });
}

app.get(
  '/api/relatorio',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const relatorio = await computeReportForRequest(req);
      res.json({ relatorio });
    } catch (err) {
      console.error('GET /api/relatorio failed:', err);
      res.status(500).json({ error: 'Erro ao gerar relatório.' });
    }
  }
);

// ---------- Photo / Camera OCR Extraction (Gemini Vision, store: false) ----------
const ocrExtractSchema = z.object({
  images: z
    .array(
      z.object({
        dataUri: z
          .string()
          .min(20)
          .max(6_000_000, 'Cada imagem deve ter no máximo 4 MB.')
          .refine(
            (v) => /^data:image\/(jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(v),
            { message: 'Apenas imagens JPEG, PNG ou WebP são suportadas.' }
          ),
      })
    )
    .min(1, 'Envie pelo menos uma fotografia do documento.')
    .max(2, 'Envie no máximo duas fotografias (frente e verso).'),
});

function detectImageMimeFromBytes(
  buf: Buffer
): 'image/jpeg' | 'image/png' | 'image/webp' | null {
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
    return 'image/jpeg';
  }
  if (
    buf.length >= 8 &&
    buf[0] === 0x89 &&
    buf[1] === 0x50 &&
    buf[2] === 0x4e &&
    buf[3] === 0x47
  ) {
    return 'image/png';
  }
  if (
    buf.length >= 12 &&
    buf.subarray(0, 4).toString('ascii') === 'RIFF' &&
    buf.subarray(8, 12).toString('ascii') === 'WEBP'
  ) {
    return 'image/webp';
  }
  return null;
}

app.post(
  '/api/ocr/extract-citizen',
  requireAuth,
  requireApproved,
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const parsed = ocrExtractSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({
          error: parsed.error.issues[0]?.message ?? 'Fotografias inválidas.',
        });
        return;
      }

      const ocrImages: OcrImageInput[] = [];
      for (const item of parsed.data.images) {
        const base64 = item.dataUri.slice(item.dataUri.indexOf(',') + 1);
        const buf = Buffer.from(base64, 'base64');
        if (buf.length === 0 || buf.length > 4 * 1024 * 1024) {
          res.status(400).json({
            error: 'Cada fotografia deve ter até 4 MB.',
          });
          return;
        }
        const realMime = detectImageMimeFromBytes(buf);
        if (!realMime) {
          res.status(400).json({
            error: 'Ficheiro de imagem inválido. Utilize JPEG, PNG ou WebP.',
          });
          return;
        }
        ocrImages.push({ mimeType: realMime, base64Data: base64 });
      }

      const extracted = await extractCitizenFromImages(ocrImages);

      // Match residence municipality + province accurately among active DPA 2024 entries
      let matchedMunicipioId: number | null = null;
      let matchedProvinciaResidencia: string | null = null;
      if (extracted.municipioResidencia || extracted.provinciaResidencia) {
        const allMun = await db
          .select({
            id: municipios.id,
            nome: municipios.nome,
            provincia: municipios.provincia,
          })
          .from(municipios)
          .where(eq(municipios.ativo, true));

        const provNorm = normalizeIdentityText(extracted.provinciaResidencia || '');
        const munNorm = normalizeIdentityText(extracted.municipioResidencia || '');
        const scoped = provNorm
          ? allMun.filter((m) => normalizeIdentityText(m.provincia) === provNorm)
          : allMun;
        const pool = scoped.length > 0 ? scoped : allMun;

        if (munNorm) {
          const hit =
            pool.find((m) => normalizeIdentityText(m.nome) === munNorm) ??
            pool.find((m) => {
              const mn = normalizeIdentityText(m.nome);
              return munNorm.includes(mn) || mn.includes(munNorm);
            }) ??
            allMun.find((m) => normalizeIdentityText(m.nome) === munNorm) ??
            null;
          if (hit) {
            matchedMunicipioId = hit.id;
            matchedProvinciaResidencia = hit.provincia;
          }
        }
        if (!matchedProvinciaResidencia && scoped.length > 0) {
          matchedProvinciaResidencia = scoped[0].provincia;
        }
      }

      // Immediately check duplicate BI against DB
      let duplicate: { nomeCompleto: string; arquivado: boolean } | null = null;
      if (extracted.biNumero && isValidBi(extracted.biNumero)) {
        const dup = await db
          .select({
            nomeCompleto: cidadaos.nomeCompleto,
            arquivado: cidadaos.arquivado,
          })
          .from(cidadaos)
          .where(eq(cidadaos.biNumero, extracted.biNumero))
          .limit(1);
        if (dup[0]) {
          duplicate = {
            nomeCompleto: dup[0].nomeCompleto,
            arquivado: dup[0].arquivado,
          };
        }
      }

      // Privacy-by-design: raw photos are never persisted, only audit metadata
      await logAudit({
        profile: req.profile!,
        acao: 'LEITURA_FOTOGRAFIA',
        entidade: 'cidadaos',
        detalhes: {
          imagens: ocrImages.length,
          biReconhecido: extracted.biNumero || null,
          duplicado: Boolean(duplicate),
        },
      });

      res.json({
        data: {
          ...extracted,
          provinciaResidencia:
            matchedProvinciaResidencia ?? extracted.provinciaResidencia ?? '',
          matchedMunicipioId,
        },
        duplicate,
      });
    } catch (err) {
      console.error('OCR extract failed:', err);
      res.status(502).json({
        error:
          err instanceof Error
            ? err.message
            : 'Erro ao identificar os dados da imagem.',
      });
    }
  }
);

app.get(
  '/api/relatorio/pdf',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const relatorio = await computeReportForRequest(req);
      const logo = await getLogoAsset();
      const tituloLinha1 = (await getConfigValue('titulo_linha_1')) ?? DEFAULT_TITULO_1;
      const tituloLinha2 = (await getConfigValue('titulo_linha_2')) ?? DEFAULT_TITULO_2;
      const bytes = await generateReportPdf(relatorio, {
        logoBytes: logo.bytes,
        logoMime: logo.mime,
        tituloLinha1,
        tituloLinha2,
      });

      await logAudit({
        profile: req.profile!,
        acao: 'EXPORTAR_RELATORIO_PDF',
        entidade: 'relatorio',
        detalhes: { totalRegistos: relatorio.totalRegistos },
      });

      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader(
        'Content-Disposition',
        `attachment; filename="RELATORIO_CHEGA_ANGOLA_${new Date().toISOString().slice(0, 10)}.pdf"`
      );
      res.send(Buffer.from(bytes));
    } catch (err) {
      console.error('Export report PDF failed:', err);
      res.status(500).json({ error: 'Erro ao exportar relatório em PDF.' });
    }
  }
);

app.get(
  '/api/relatorio/excel',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const relatorio = await computeReportForRequest(req);
      const buf = await generateReportExcel(relatorio);

      await logAudit({
        profile: req.profile!,
        acao: 'EXPORTAR_RELATORIO_EXCEL',
        entidade: 'relatorio',
        detalhes: { totalRegistos: relatorio.totalRegistos },
      });

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        `attachment; filename="RELATORIO_CHEGA_ANGOLA_${new Date().toISOString().slice(0, 10)}.xlsx"`
      );
      res.send(buf);
    } catch (err) {
      console.error('Export report Excel failed:', err);
      res.status(500).json({ error: 'Erro ao exportar relatório em Excel.' });
    }
  }
);

// ---------- Exports (Admin & Coordinator ONLY) ----------
app.get(
  '/api/export/pdf',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const filters = parseCitizenFilters(req.query);
      const includeExtra = req.query['includeExtra'] === 'true';
      const citizens = await queryCitizensScoped(req.profile!, {
        ...filters,
        incluirArquivados: false,
      });

      let groups = groupByMunicipio(citizens);
      if (groups.length === 0 && filters.municipioId) {
        const mun = await db
          .select()
          .from(municipios)
          .where(eq(municipios.id, filters.municipioId))
          .limit(1);
        if (mun[0]) {
          groups = [{ municipioNome: mun[0].nome, provincia: mun[0].provincia, cidadaos: [] }];
        }
      }

      const logo = await getLogoAsset();
      const tituloLinha1 = (await getConfigValue('titulo_linha_1')) ?? DEFAULT_TITULO_1;
      const tituloLinha2 = (await getConfigValue('titulo_linha_2')) ?? DEFAULT_TITULO_2;

      const pdfBytes = await generateNominalPdf(groups, {
        tituloLinha1,
        tituloLinha2,
        includeExtra,
        logoBytes: logo.bytes,
        logoMime: logo.mime,
      });

      const fileLabel =
        groups.length === 1
          ? `FICHA_${sanitizeFilename(groups[0].municipioNome)}`
          : 'FICHAS_TODOS_MUNICIPIOS';

      await logAudit({
        profile: req.profile!,
        acao: groups.length === 1 ? 'EXPORTAR_PDF' : 'EXPORTAR_PDF_TODOS',
        entidade: 'cidadaos',
        detalhes: {
          municipios: groups.map((g) => g.municipioNome),
          totalRegistos: citizens.length,
          includeExtra,
        },
      });

      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', `attachment; filename="${fileLabel}.pdf"`);
      res.send(Buffer.from(pdfBytes));
    } catch (err) {
      console.error('Export PDF failed:', err);
      res.status(500).json({ error: 'Erro ao gerar ficheiro PDF.' });
    }
  }
);

app.get(
  '/api/export/zip',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const filters = parseCitizenFilters(req.query);
      const includeExtra = req.query['includeExtra'] === 'true';
      const citizens = await queryCitizensScoped(req.profile!, {
        ...filters,
        incluirArquivados: false,
      });
      const groups = groupByMunicipio(citizens);

      const logo = await getLogoAsset();
      const tituloLinha1 = (await getConfigValue('titulo_linha_1')) ?? DEFAULT_TITULO_1;
      const tituloLinha2 = (await getConfigValue('titulo_linha_2')) ?? DEFAULT_TITULO_2;

      const zip = new JSZip();
      for (const group of groups) {
        const pdfBytes = await generateNominalPdf([group], {
          tituloLinha1,
          tituloLinha2,
          includeExtra,
          logoBytes: logo.bytes,
          logoMime: logo.mime,
        });
        zip.file(
          `CHEGA_ANGOLA_${sanitizeFilename(group.provincia)}_${sanitizeFilename(group.municipioNome)}.pdf`,
          pdfBytes
        );
      }

      const zipBuffer = await zip.generateAsync({ type: 'nodebuffer' });

      await logAudit({
        profile: req.profile!,
        acao: 'EXPORTAR_ZIP',
        entidade: 'cidadaos',
        detalhes: {
          municipios: groups.length,
          totalRegistos: citizens.length,
          includeExtra,
        },
      });

      res.setHeader('Content-Type', 'application/zip');
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="CHEGA_ANGOLA_FICHAS_MUNICIPIOS.zip"'
      );
      res.send(zipBuffer);
    } catch (err) {
      console.error('Export ZIP failed:', err);
      res.status(500).json({ error: 'Erro ao gerar arquivo ZIP.' });
    }
  }
);

app.get(
  '/api/export/excel',
  requireAuth,
  requireRoles('administrador', 'coordenador'),
  async (req: AuthRequest, res: Response) => {
    try {
      await ensureSeeded();
      const filters = parseCitizenFilters(req.query);
      const includeExtra = req.query['includeExtra'] === 'true';
      const citizens = await queryCitizensScoped(req.profile!, {
        ...filters,
        incluirArquivados: false,
      });

      let groups = groupByMunicipio(citizens);
      if (groups.length === 0 && filters.municipioId) {
        const mun = await db
          .select()
          .from(municipios)
          .where(eq(municipios.id, filters.municipioId))
          .limit(1);
        if (mun[0]) {
          groups = [{ municipioNome: mun[0].nome, provincia: mun[0].provincia, cidadaos: [] }];
        }
      }

      const logo = await getLogoAsset();
      const tituloLinha1 = (await getConfigValue('titulo_linha_1')) ?? DEFAULT_TITULO_1;
      const tituloLinha2 = (await getConfigValue('titulo_linha_2')) ?? DEFAULT_TITULO_2;

      const xlsxBuf = await generateNominalExcel(groups, {
        tituloLinha1,
        tituloLinha2,
        includeExtra,
        logoBytes: logo.bytes,
        logoExtension: logo.extension,
      });

      const fileLabel =
        groups.length === 1
          ? `FICHA_${sanitizeFilename(groups[0].municipioNome)}`
          : 'CHEGA_ANGOLA_RELACAO_GERAL';

      await logAudit({
        profile: req.profile!,
        acao: 'EXPORTAR_EXCEL',
        entidade: 'cidadaos',
        detalhes: {
          municipios: groups.map((g) => g.municipioNome),
          totalRegistos: citizens.length,
          includeExtra,
        },
      });

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${fileLabel}.xlsx"`);
      res.send(xlsxBuf);
    } catch (err) {
      console.error('Export Excel failed:', err);
      res.status(500).json({ error: 'Erro ao gerar ficheiro Excel.' });
    }
  }
);

// ---------- Admin Endpoints ----------
app.get(
  '/api/users',
  requireAuth,
  requireRoles('administrador'),
  async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({
          id: profiles.id,
          uid: profiles.uid,
          email: profiles.email,
          nome: profiles.nome,
          telefone: profiles.telefone,
          municipioId: profiles.municipioId,
          municipioNome: municipios.nome,
          municipioProvincia: municipios.provincia,
          role: profiles.role,
          status: profiles.status,
          registoCompleto: profiles.registoCompleto,
          createdAt: profiles.createdAt,
        })
        .from(profiles)
        .leftJoin(municipios, eq(profiles.municipioId, municipios.id))
        .orderBy(desc(profiles.createdAt));

      res.json({
        users: rows.map((u) => ({
          ...u,
          createdAt: u.createdAt.toISOString(),
        })),
      });
    } catch (err) {
      console.error('GET /api/users failed:', err);
      res.status(500).json({ error: 'Erro ao carregar utilizadores.' });
    }
  }
);

const userUpdateSchema = z.object({
  role: z.enum(['administrador', 'coordenador', 'operador']).optional(),
  status: z.enum(['pendente', 'aprovado', 'rejeitado']).optional(),
  municipioId: z.number().int().positive().nullable().optional(),
});

app.patch(
  '/api/users/:id',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const id = Number(req.params['id']);
      if (!Number.isInteger(id) || id <= 0) {
        res.status(400).json({ error: 'Identificador inválido.' });
        return;
      }
      const parsed = userUpdateSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: 'Dados inválidos.' });
        return;
      }

      const targetRows = await db
        .select({ id: profiles.id, email: profiles.email })
        .from(profiles)
        .where(eq(profiles.id, id))
        .limit(1);
      const target = targetRows[0];
      if (!target) {
        res.status(404).json({ error: 'Utilizador não encontrado.' });
        return;
      }

      if (
        target.email.toLowerCase() === MASTER_ADMIN_EMAIL &&
        ((parsed.data.role && parsed.data.role !== 'administrador') ||
          (parsed.data.status && parsed.data.status !== 'aprovado'))
      ) {
        res.status(403).json({
          error: 'Não é permitido remover privilégios ou bloquear a conta master.',
        });
        return;
      }

      const patch: Record<string, unknown> = { updatedAt: new Date() };
      if (parsed.data.role !== undefined) patch['role'] = parsed.data.role;
      if (parsed.data.status !== undefined) patch['status'] = parsed.data.status;
      if (parsed.data.municipioId !== undefined) {
        patch['municipioId'] = parsed.data.municipioId;
      }

      const updated = await db
        .update(profiles)
        .set(patch)
        .where(eq(profiles.id, id))
        .returning({
          id: profiles.id,
          uid: profiles.uid,
          email: profiles.email,
          nome: profiles.nome,
          telefone: profiles.telefone,
          municipioId: profiles.municipioId,
          role: profiles.role,
          status: profiles.status,
          registoCompleto: profiles.registoCompleto,
          createdAt: profiles.createdAt,
        });

      // Immediately revoke active sessions if account is suspended or rejected
      if (parsed.data.status === 'rejeitado' || parsed.data.status === 'pendente') {
        await db.delete(sessions).where(eq(sessions.userId, id));
      }

      await logAudit({
        profile: req.profile!,
        acao: parsed.data.status === 'aprovado' ? 'APROVAR_UTILIZADOR' : 'ALTERAR_PERFIL',
        entidade: 'profiles',
        entidadeId: id,
        detalhes: parsed.data as Record<string, unknown>,
      });

      res.json({ user: updated[0] });
    } catch (err) {
      console.error('PATCH /api/users/:id failed:', err);
      res.status(500).json({ error: 'Erro ao atualizar utilizador.' });
    }
  }
);

app.get(
  '/api/auditoria',
  requireAuth,
  requireRoles('administrador'),
  async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select()
        .from(auditoria)
        .orderBy(desc(auditoria.createdAt))
        .limit(300);
      res.json({
        logs: rows.map((r) => ({
          ...r,
          createdAt: r.createdAt.toISOString(),
        })),
      });
    } catch (err) {
      console.error('GET /api/auditoria failed:', err);
      res.status(500).json({ error: 'Erro ao carregar registo de auditoria.' });
    }
  }
);

const logoUploadSchema = z.object({
  dataUri: z
    .string()
    .max(3_000_000, 'Imagem demasiado grande (máx. 2 MB).')
    .refine((v) => /^data:image\/(png|jpeg|jpg);base64,[A-Za-z0-9+/=]+$/.test(v), {
      message: 'Apenas imagens PNG ou JPEG são permitidas.',
    }),
});

app.post(
  '/api/config/logo',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const parsed = logoUploadSchema.safeParse(req.body);
      if (!parsed.success) {
        res.status(400).json({ error: parsed.error.issues[0]?.message ?? 'Imagem inválida.' });
        return;
      }
      const { dataUri } = parsed.data;
      const base64 = dataUri.slice(dataUri.indexOf(',') + 1);
      const buf = Buffer.from(base64, 'base64');
      if (buf.length > 2 * 1024 * 1024) {
        res.status(400).json({ error: 'A imagem não pode ultrapassar 2 MB.' });
        return;
      }
      // Basic magic bytes verification for PNG or JPEG
      const isPng =
        buf.length >= 8 &&
        buf[0] === 0x89 &&
        buf[1] === 0x50 &&
        buf[2] === 0x4e &&
        buf[3] === 0x47;
      const isJpeg =
        buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff;
      if (!isPng && !isJpeg) {
        res.status(400).json({ error: 'Ficheiro de imagem inválido (use PNG ou JPEG).' });
        return;
      }

      await db
        .insert(configuracoes)
        .values({
          chave: 'logo_data_uri',
          valor: dataUri,
          updatedBy: req.profile!.id,
          updatedAt: new Date(),
        })
        .onConflictDoUpdate({
          target: configuracoes.chave,
          set: {
            valor: dataUri,
            updatedBy: req.profile!.id,
            updatedAt: new Date(),
          },
        });

      await logAudit({
        profile: req.profile!,
        acao: 'UPLOAD_LOGO',
        entidade: 'configuracoes',
        entidadeId: 'logo_data_uri',
        detalhes: { sizeBytes: buf.length, type: isPng ? 'png' : 'jpeg' },
      });

      res.json({ ok: true, logoUrl: dataUri });
    } catch (err) {
      console.error('Logo upload failed:', err);
      res.status(500).json({ error: 'Erro ao guardar o logótipo.' });
    }
  }
);

app.delete(
  '/api/config/logo',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      await db.delete(configuracoes).where(eq(configuracoes.chave, 'logo_data_uri'));
      await logAudit({
        profile: req.profile!,
        acao: 'REPOR_LOGO',
        entidade: 'configuracoes',
        entidadeId: 'logo_data_uri',
      });
      res.json({ ok: true, logoUrl: DEFAULT_LOGO_URL });
    } catch (err) {
      console.error('Logo reset failed:', err);
      res.status(500).json({ error: 'Erro ao repor o logótipo.' });
    }
  }
);

app.get(
  '/api/backup',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const [muns, cids, profs, logs] = await Promise.all([
        db.select().from(municipios),
        db.select().from(cidadaos),
        db
          .select({
            id: profiles.id,
            email: profiles.email,
            nome: profiles.nome,
            telefone: profiles.telefone,
            municipioId: profiles.municipioId,
            role: profiles.role,
            status: profiles.status,
            createdAt: profiles.createdAt,
          })
          .from(profiles),
        db.select().from(auditoria).orderBy(desc(auditoria.createdAt)).limit(500),
      ]);

      await logAudit({
        profile: req.profile!,
        acao: 'BACKUP',
        entidade: 'sistema',
        detalhes: {
          municipios: muns.length,
          cidadaos: cids.length,
          utilizadores: profs.length,
        },
      });

      const payload = {
        exportadoEm: new Date().toISOString(),
        sistema: 'Cadastro CHEGA-ANGOLA',
        municipios: muns,
        cidadaos: cids,
        profiles: profs,
        auditoria: logs,
      };

      const stamp = new Date().toISOString().slice(0, 10);
      res.setHeader('Content-Type', 'application/json');
      res.setHeader(
        'Content-Disposition',
        `attachment; filename="BACKUP_CHEGA_ANGOLA_${stamp}.json"`
      );
      res.send(JSON.stringify(payload, null, 2));
    } catch (err) {
      console.error('Backup failed:', err);
      res.status(500).json({ error: 'Erro ao gerar cópia de segurança.' });
    }
  }
);

app.post(
  '/api/seed-ficticios',
  requireAuth,
  requireRoles('administrador'),
  async (req: AuthRequest, res: Response) => {
    try {
      const inserted = await insertFictionalCitizens();
      await logAudit({
        profile: req.profile!,
        acao: 'SEED_FICTICIOS',
        entidade: 'cidadaos',
        detalhes: { inseridos: inserted },
      });
      res.json({ inseridos: inserted });
    } catch (err) {
      console.error('Seed fictional citizens failed:', err);
      res.status(500).json({ error: 'Erro ao carregar dados fictícios.' });
    }
  }
);

app.get(
  '/api/docs/supabase-sql',
  requireAuth,
  requireRoles('administrador'),
  async (_req: AuthRequest, res: Response) => {
    try {
      const sqlContent = await fs.readFile(
        path.resolve(process.cwd(), 'supabase', 'schema.sql'),
        'utf-8'
      );
      res.setHeader('Content-Type', 'text/plain; charset=utf-8');
      res.send(sqlContent);
    } catch {
      res.status(404).json({ error: 'Ficheiro SQL não encontrado.' });
    }
  }
);

app.get(
  '/api/docs/supabase-guide',
  requireAuth,
  requireRoles('administrador'),
  async (_req: AuthRequest, res: Response) => {
    try {
      const mdContent = await fs.readFile(
        path.resolve(process.cwd(), 'supabase', 'DEPLOY_SUPABASE_VERCEL.md'),
        'utf-8'
      );
      res.setHeader('Content-Type', 'text/plain; charset=utf-8');
      res.send(mdContent);
    } catch {
      res.status(404).json({ error: 'Guia não encontrado.' });
    }
  }
);

// ---------- Vite / Static Serving ----------
async function startServer() {
  const isProd = process.env['NODE_ENV'] === 'production';

  if (!isProd) {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Cadastro CHEGA-ANGOLA server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Fatal server startup error:', err);
  process.exit(1);
});
