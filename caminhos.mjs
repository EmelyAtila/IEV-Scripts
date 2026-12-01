// Caminhos usados pelos scripts do otools, num lugar só, para tudo rodar em qualquer computador.
//
//   OTOOLS     a pasta otools (onde está este arquivo)
//   PLANILHAS  a pasta de dados. Padrão: a pasta "planilhas" ao lado do otools
//              (<pasta de trabalho>\otools + <pasta de trabalho>\planilhas).
//              Para usar outra: variável de ambiente IEV_PLANILHAS (ex.: setx IEV_PLANILHAS "D:\Trabalho\planilhas").
//   RAIZ       a pasta que contém a PLANILHAS (os caminhos "planilhas\..." guardados pelo robô são relativos a ela)
//   PERFIL     perfil do Chrome do robô (porta 9222). Padrão: %USERPROFILE%\chrome-cdp; outro: IEV_CHROME_PERFIL
//   PYTHON     Python do ambiente do otools (criado pelo instalar.cmd, que roda "uv sync")
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const OTOOLS = path.dirname(fileURLToPath(import.meta.url));
export const PLANILHAS = path.resolve(process.env.IEV_PLANILHAS || path.join(path.dirname(OTOOLS), 'planilhas'));
export const RAIZ = path.dirname(PLANILHAS);
export const PERFIL = process.env.IEV_CHROME_PERFIL || path.join(os.homedir(), 'chrome-cdp');
export const PYTHON = path.join(OTOOLS, '.venv', 'Scripts', 'python.exe');
