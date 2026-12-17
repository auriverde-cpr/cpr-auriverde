// ============================================================================
// atualizar-precos.mjs
// Baixa o histórico de preços diários da EPAGRI/Cepa, extrai o último preço
// ("Val. Mais Comum") de Soja e Milho na praça EXTREMO OESTE e grava precos.json.
//
// Uso:  node scripts/atualizar-precos.mjs
// Requer: Node 18+ (fetch nativo) e o pacote "xlsx" (SheetJS).
//         npm install xlsx     (a GitHub Action já faz isso)
//
// Resiliência: se o download da EPAGRI falhar (ex.: WAF bloqueando o IP do
// runner do GitHub), o script NÃO falha o workflow — mantém o precos.json atual
// e apenas emite um aviso. Assim o app continua com o último preço conhecido
// (ele também tem um snapshot embutido como fallback) e não há e-mail de erro.
// ============================================================================

import * as XLSX from 'xlsx';
import { writeFileSync } from 'node:fs';

const URL_XLSX = 'https://docweb.epagri.sc.gov.br/website_cepa/precos/Historico_precos_diario.xlsx';
const PRACA_ALVO = 'extremo oeste';                 // nom_praca desejada (comparação sem acento/caixa)
const PRODUTOS = { soja: 'soja', milho: 'milho', trigo: 'trigo' };  // casa pelo INÍCIO do nome do produto
const TENTATIVAS = 3;                               // nº de tentativas de download
const ESPERA_MS  = 4000;                            // espera entre tentativas

const MESES = {
  janeiro:1, fevereiro:2, marco:3, abril:4, maio:5, junho:6,
  julho:7, agosto:8, setembro:9, outubro:10, novembro:11, dezembro:12
};

const norm = s => String(s ?? '')
  .normalize('NFD').replace(/\p{Diacritic}/gu, '')   // remove acentos
  .trim().toLowerCase();

const fmtValor = v => Number(v).toFixed(2).replace('.', ',');            // 130 -> "130,00"
const fmtData  = (a,m,d) => `${String(d).padStart(2,'0')}/${String(m).padStart(2,'0')}/${a}`;
const sleep    = ms => new Promise(r => setTimeout(r, ms));

// Baixa o xlsx com cabeçalhos de navegador e algumas tentativas (contorna WAF/instabilidade).
async function baixarXlsx(){
  const headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*',
    'Accept-Language': 'pt-BR,pt;q=0.9'
  };
  let ultimoErro;
  for(let t=1; t<=TENTATIVAS; t++){
    try{
      console.log(`Baixando xlsx da EPAGRI (tentativa ${t}/${TENTATIVAS})...`);
      const resp = await fetch(URL_XLSX, { headers, redirect: 'follow' });
      if(!resp.ok) throw new Error('HTTP ' + resp.status);
      const buf = Buffer.from(await resp.arrayBuffer());
      // Sanidade: um xlsx é um ZIP e começa com "PK". Se vier HTML (página de bloqueio), avisa.
      if(buf.length < 1000 || buf[0] !== 0x50 || buf[1] !== 0x4B)
        throw new Error('resposta não é um xlsx válido (possível página de bloqueio/WAF)');
      return buf;
    }catch(e){
      ultimoErro = e;
      console.warn(`  tentativa ${t} falhou: ${e.message}`);
      if(t < TENTATIVAS) await sleep(ESPERA_MS);
    }
  }
  throw new Error('não foi possível baixar a planilha da EPAGRI: ' + (ultimoErro?.message || 'erro desconhecido'));
}

async function main(){
  const buf = await baixarXlsx();

  const wb = XLSX.read(buf, { type:'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const linhas = XLSX.utils.sheet_to_json(ws, { header:1, blankrows:false });

  // Localiza a linha de cabeçalho (a que contém "Produto" e "nom_praca").
  const hIdx = linhas.findIndex(r => r.some(c=>norm(c)==='produto') && r.some(c=>norm(c)==='nom_praca'));
  if(hIdx < 0) throw new Error('Cabeçalho (Produto / nom_praca) não encontrado.');
  const head = linhas[hIdx].map(norm);

  const col = alvo => head.findIndex(h => h === alvo);
  const cAno    = 0;                              // 1ª coluna = ano (rótulo "Ano / Mês / Dia")
  const cMes    = col('mes preco');
  const cDia    = col('dia');
  const cProd   = col('produto');
  const cPraca  = col('nom_praca');
  const cComum  = col('val. mais comum');
  if([cMes,cDia,cProd,cPraca,cComum].some(i=>i<0))
    throw new Error('Alguma coluna esperada não foi encontrada no cabeçalho.');

  // Varre os dados guardando, por produto, a linha de data mais recente em Extremo Oeste.
  const melhor = {}; // chave -> {rank, valor, a, m, d}
  for(let i=hIdx+1; i<linhas.length; i++){
    const r = linhas[i];
    if(norm(r[cPraca]) !== PRACA_ALVO) continue;

    const prod = norm(r[cProd]);
    let chave = null;
    for(const [k,pref] of Object.entries(PRODUTOS)) if(prod.startsWith(pref)) chave = k;
    if(!chave) continue;

    const a = Number(r[cAno]);
    const m = MESES[norm(r[cMes])];
    const d = Number(r[cDia]);
    const comum = r[cComum];
    if(!a || !m || !d || comum==null || comum==='') continue;

    const rank = a*10000 + m*100 + d;
    if(!melhor[chave] || rank > melhor[chave].rank){
      melhor[chave] = { rank, valor: comum, a, m, d };
    }
  }

  if(!melhor.soja || !melhor.milho)
    throw new Error('Não encontrei preço de soja e/ou milho para Extremo Oeste.');

  const bloco = m => ({ valor: fmtValor(m.valor), data: fmtData(m.a, m.m, m.d) });
  const out = {
    soja:  bloco(melhor.soja),
    milho: bloco(melhor.milho),
    fonte: 'EPAGRI/Cepa - praca Extremo Oeste - Val. Mais Comum',
    atualizado_em: new Date().toISOString().slice(0,10)
  };
  if(melhor.trigo) out.trigo = bloco(melhor.trigo);   // trigo é opcional
  else console.warn('Aviso: preço de trigo não encontrado para Extremo Oeste.');

  writeFileSync('precos.json', JSON.stringify(out, null, 2) + '\n', 'utf8');
  console.log('precos.json gravado:', JSON.stringify(out));
}

main().catch(e => {
  // Falha real (após as TENTATIVAS de download): FALHA o workflow de propósito,
  // para o GitHub enviar o e-mail de aviso. Assim você fica sabendo quando o preço
  // não atualizou. O app continua funcionando com o último preço conhecido.
  console.error('ERRO:', e.message);
  console.log(`::error title=EPAGRI indisponível::precos.json NÃO foi atualizado — ${e.message}. Rode novamente mais tarde ou atualize o preço manualmente.`);
  process.exit(1);
});
