/**
 * ENVIO DE MENSAGENS - VESTIBULAR (WhatsApp)
 * ------------------------------------------
 * Lê a planilha de interessados, escolhe a mensagem da DATA de hoje
 * e envia para TODOS os contatos da planilha. Quem já recebeu a
 * mensagem daquela data é pulado (não recebe duas vezes).
 *
 * COMO RODAR:
 *   node enviar.js              -> envia a mensagem agendada para HOJE
 *   node enviar.js --simular    -> só mostra o que faria, SEM enviar nada
 *   node enviar.js 2026-06-16   -> força a mensagem de uma data específica
 *   node enviar.js 2026-06-16 --simular  -> simula uma data específica
 */

// ╔══════════════════════════════════════════════════════════════╗
// ║  CONFIGURAÇÃO — EDITE SOMENTE ESTE BLOCO                       ║
// ╚══════════════════════════════════════════════════════════════╝

// Nome do arquivo da planilha (deixe na MESMA pasta deste script)
const ARQUIVO = 'contatos.xlsx';

// DDD usado quando o número vem sem DDD na planilha
const DDD_PADRAO = '64';

// Intervalo (em segundos) entre uma mensagem e outra.
// Quanto MAIOR, mais seguro contra bloqueio. Aumentado após restrição.
const INTERVALO_MIN = 45;
const INTERVALO_MAX = 90;

// A cada quantas mensagens o programa faz uma PAUSA LONGA (descanso).
// Isso imita comportamento humano e reduz muito o risco de bloqueio.
const TAMANHO_LOTE = 15;
// Duração da pausa longa entre os lotes (em segundos).
const PAUSA_LOTE_MIN = 180;   // 3 minutos
const PAUSA_LOTE_MAX = 360;   // 6 minutos

// AS MENSAGENS DA CAMPANHA.
// A chave é a DATA do envio (formato AAAA-MM-DD).
// Você pode usar {primeiro_nome} e {nome} dentro do texto que o script troca
// pelo nome do contato. Use crase (`) para escrever em várias linhas.
//
// >>> TROQUE as datas e os textos abaixo pelos seus reais. <<<
const CAMPANHA = {

  '2026-06-16': `Olá, {primeiro_nome}! A FAQUI agradece sua inscrição no Vestibular 2026-2 e lhe deseja muito sucesso nessa etapa!
Lembramos que a prova será realizada no dia *28 de junho de 2026.
Até o dia 27 de junho você receberá mais três mensagens com informações importantes e orientações úteis para que esteja bem preparado(a) para o dia da prova.
Fique atento(a) e conte conosco!`,

  '2026-06-22': `Olá, {primeiro_nome}! Aqui vai uma novidade muito especial para você, que se candidatou ao nosso vestibular!
A FAQUI acaba de ser aprovada para se tornar o UNIQUI – Centro Universitário de Quirinópolis, restando apenas a publicação da Portaria do Ministério da Educação. Esse reconhecimento é resultado de mais de 20 anos de trabalho sério e de compromisso com a qualidade do ensino.
E não se esqueça:  o Vestibular 2026-2 será no dia 28 de junho!
A prova será composta por:
✍️ Redação (20 a 30 linhas); e
📝 Questões de múltipla escolha de Língua Portuguesa, Matemática, História, Geografia, Física, Química, Biologia e uma língua estrangeira (Inglês ou Espanhol).
Continue acompanhando nossas mensagens. Em breve enviaremos mais dicas importantes para você chegar ainda mais preparado. Boa sorte e até o vestibular!`,

  '2026-06-26': `Olá, {primeiro_nome}! Falta pouco para o Vestibular FAQUI 2026-2!
Anote estas informações importantes:
Início da prova: 9h00
Abertura dos portões: 8h30
Duração da prova: 4 horas
Atenção: a prova deverá ser realizada exclusivamente com caneta transparente de tinta AZUL ou PRETA. O uso de qualquer outra caneta ou cor poderá resultar na desclassificação do candidato.
Programe-se para chegar com antecedência e evite imprevistos. Estamos na torcida pelo seu sucesso e esperamos você no dia 28 de junho!`,

  '2026-06-27': `Olá, {primeiro_nome}! 🎓 É amanhã! O grande dia do Vestibular FAQUI 2026-2 chegou!
Para que tudo ocorra tranquilamente, lembre-se de:
Chegar com pelo menos 20 minutos de antecedência;
Trazer caneta transparente de tinta azul ou preta;
Usar roupa leve e confortável.
Estamos ansiosos para recebê-lo e desejamos muito sucesso nesta nova etapa da sua trajetória!
Em caso de qualquer dúvida, ligue ou envie uma mensagem pelo WhatsApp para (64) 99274-0189.
Boa prova! Nos vemos amanhã! 🍀`,

  // Adicione/remova datas conforme precisar. É só copiar uma linha acima.

};

// ╔══════════════════════════════════════════════════════════════╗
// ║  DAQUI PRA BAIXO NÃO PRECISA MEXER                            ║
// ╚══════════════════════════════════════════════════════════════╝

const fs = require('fs');
const XLSX = require('xlsx');

const COL_NOME = 'Nome Completo';
const COL_TEL = 'Telefone';
const ARQ_ENVIADOS = 'enviados.json';

// ---------- utilidades ----------
function dataHojeBR() {
  const f = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Sao_Paulo', year: 'numeric', month: '2-digit', day: '2-digit'
  });
  return f.format(new Date()); // AAAA-MM-DD
}

function esperar(ms) { return new Promise(r => setTimeout(r, ms)); }

function normalizarTelefone(bruto) {
  if (bruto === null || bruto === undefined) return { ok: false, motivo: 'vazio' };
  let d = String(bruto).replace(/\D/g, '').replace(/^0+/, '');
  if (d.length === 0) return { ok: false, motivo: 'vazio' };
  if (d.startsWith('55') && d.length === 13) return { ok: true, numero: d };
  if (d.startsWith('55') && d.length === 12) return { ok: true, numero: '55' + d.slice(2, 4) + '9' + d.slice(4), aviso: '9o digito inserido' };
  if (d.length === 11) return { ok: true, numero: '55' + d };
  if (d.length === 10) return { ok: true, numero: '55' + d.slice(0, 2) + '9' + d.slice(2), aviso: '9o digito inserido' };
  if (d.length === 9) return { ok: true, numero: '55' + DDD_PADRAO + d, aviso: 'sem DDD, assumido ' + DDD_PADRAO };
  return { ok: false, motivo: `invalido (${d.length} digitos)` };
}

function montarMensagem(tpl, nome) {
  const limpo = String(nome || '').trim();
  const primeiro = limpo.split(/\s+/)[0] || '';
  return tpl.replace(/\{primeiro_nome\}/g, primeiro).replace(/\{nome\}/g, limpo);
}

function carregarEnviados() {
  try { return JSON.parse(fs.readFileSync(ARQ_ENVIADOS, 'utf8')); }
  catch { return {}; }
}
function salvarEnviados(obj) {
  fs.writeFileSync(ARQ_ENVIADOS, JSON.stringify(obj, null, 2));
}

// ---------- leitura e preparo ----------
function lerContatos() {
  if (!fs.existsSync(ARQUIVO)) {
    console.error(`\n❌ Não encontrei o arquivo "${ARQUIVO}" nesta pasta.`);
    process.exit(1);
  }
  const wb = XLSX.readFile(ARQUIVO);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const linhas = XLSX.utils.sheet_to_json(ws, { defval: '' });

  const validos = [];
  const invalidos = [];
  const revisar = [];
  for (const l of linhas) {
    const nome = l[COL_NOME];
    const r = normalizarTelefone(l[COL_TEL]);
    if (!r.ok) { invalidos.push({ nome, tel: l[COL_TEL], motivo: r.motivo }); continue; }
    validos.push({ nome, numero: r.numero, original: l[COL_TEL] });
    if (r.aviso) revisar.push({ nome, tel: l[COL_TEL], numero: r.numero, aviso: r.aviso });
  }
  return { validos, invalidos, revisar, total: linhas.length };
}

// ---------- programa ----------
async function main() {
  const args = process.argv.slice(2);
  const simular = args.includes('--simular');
  const argData = args.find(a => /^\d{4}-\d{2}-\d{2}$/.test(a));
  const alvo = argData || dataHojeBR();

  console.log('\n=============================================');
  console.log(`  Data alvo: ${alvo}  ${simular ? '(MODO SIMULAÇÃO)' : ''}`);
  console.log('=============================================\n');

  const tpl = CAMPANHA[alvo];
  if (!tpl) {
    console.log(`⚠ Nenhuma mensagem cadastrada para a data ${alvo}.`);
    console.log('Datas com mensagem configurada:');
    Object.keys(CAMPANHA).forEach(d => console.log('   - ' + d));
    console.log('\nNada foi enviado. Cadastre a data no bloco CAMPANHA ou rode com a data certa.');
    return;
  }

  const { validos, invalidos, revisar, total } = lerContatos();
  console.log(`Contatos na planilha: ${total}`);
  console.log(`Válidos para envio: ${validos.length} | Para revisar: ${revisar.length} | Inválidos (pulados): ${invalidos.length}\n`);

  if (revisar.length) {
    console.log('⚠ Números ajustados automaticamente (confira se quiser):');
    revisar.forEach(r => console.log(`   ${r.nome} | "${r.tel}" -> ${r.numero} (${r.aviso})`));
    console.log('');
  }
  if (invalidos.length) {
    console.log('✗ Números inválidos que serão PULADOS:');
    invalidos.forEach(r => console.log(`   ${r.nome} | "${r.tel}" -> ${r.motivo}`));
    console.log('');
  }

  const enviados = carregarEnviados();
  const jaEnviados = new Set(enviados[alvo] || []);
  const pendentes = validos.filter(c => !jaEnviados.has(c.numero));

  console.log(`Já receberam a mensagem de ${alvo}: ${jaEnviados.size}`);
  console.log(`Vão receber agora: ${pendentes.length}\n`);

  // Prévia da mensagem (com o nome do primeiro pendente, se houver)
  const exemploNome = pendentes[0] ? pendentes[0].nome : 'Fulano de Tal';
  console.log('───── Prévia da mensagem ─────');
  console.log(montarMensagem(tpl, exemploNome));
  console.log('──────────────────────────────\n');

  if (simular) {
    console.log('MODO SIMULAÇÃO — destinatários que receberiam agora:');
    pendentes.forEach((c, i) => console.log(`   ${i + 1}. ${c.nome} -> ${c.numero}`));
    console.log('\nNada foi enviado (simulação). Rode sem --simular para enviar de verdade.');
    return;
  }

  if (pendentes.length === 0) {
    console.log('✅ Todo mundo dessa data já recebeu. Nada a fazer.');
    return;
  }

  // ----- conexão com o WhatsApp -----
  const { Client, LocalAuth } = require('whatsapp-web.js');
  const qrcode = require('qrcode-terminal');

  const client = new Client({
    authStrategy: new LocalAuth(),
    puppeteer: { headless: true, args: ['--no-sandbox', '--disable-setuid-sandbox'] }
  });

  client.on('qr', async qr => {
    console.log('\n📲 QR Code gerado! Conecte o WhatsApp do número de envio:');
    console.log('   WhatsApp no celular > Aparelhos conectados > Conectar um aparelho\n');

    // 1) tenta mostrar no terminal (nem sempre desenha no Windows)
    try { qrcode.generate(qr, { small: true }); } catch (e) {}

    // 2) salva como IMAGEM na pasta (jeito mais confiável)
    try {
      const qrImage = require('qrcode');
      await qrImage.toFile('qrcode.png', qr, { width: 500, margin: 2 });
      console.log('\n   >>> Se o QR acima não aparecer direito, abra o arquivo');
      console.log('       QRCODE.PNG que apareceu na pasta e escaneie por ele. <<<\n');
    } catch (e) {
      console.log('   (não consegui gerar a imagem do QR: ' + e.message + ')');
    }
  });

  let jaProcessando = false; // trava: garante que o envio rode UMA vez só
  client.on('ready', async () => {
    if (jaProcessando) return; // ignora evento "conectado" repetido
    jaProcessando = true;
    console.log('\n✅ WhatsApp conectado! Iniciando envios...\n');
    const relatorio = [['nome', 'numero', 'status', 'detalhe']];
    let enviadosCount = 0, falhas = 0, foraWpp = 0;

    for (let i = 0; i < pendentes.length; i++) {
      const c = pendentes[i];
      const prefixo = `[${i + 1}/${pendentes.length}] ${c.nome}`;

      // proteção extra: se por algum motivo já foi enviado, pula
      if (jaEnviados.has(c.numero)) {
        console.log(`↷ ${prefixo} -> já recebeu, pulando`);
        continue;
      }

      try {
        // Confirma se o número existe no WhatsApp (e pega o ID correto)
        const idInfo = await client.getNumberId(c.numero);
        if (!idInfo) {
          foraWpp++;
          console.log(`⊘ ${prefixo} -> número não está no WhatsApp`);
          relatorio.push([c.nome, c.numero, 'fora_whatsapp', '']);
          continue;
        }
        const texto = montarMensagem(tpl, c.nome);
        await client.sendMessage(idInfo._serialized, texto);
        enviadosCount++;
        console.log(`✓ ${prefixo} -> enviado`);
        relatorio.push([c.nome, c.numero, 'enviado', '']);

        // marca como enviado e salva NA HORA (se travar, não reenvia)
        jaEnviados.add(c.numero);
        enviados[alvo] = Array.from(jaEnviados);
        salvarEnviados(enviados);
      } catch (e) {
        falhas++;
        console.log(`✗ ${prefixo} -> FALHOU: ${e.message}`);
        relatorio.push([c.nome, c.numero, 'falha', String(e.message).replace(/[\n,]/g, ' ')]);
      }

      // pausa entre os envios (menos no último)
      if (i < pendentes.length - 1) {
        // a cada TAMANHO_LOTE mensagens, faz uma pausa longa (descanso)
        const enviadosNoLote = (i + 1) % TAMANHO_LOTE === 0;
        if (enviadosNoLote) {
          const seg = Math.floor(Math.random() * (PAUSA_LOTE_MAX - PAUSA_LOTE_MIN + 1)) + PAUSA_LOTE_MIN;
          const min = (seg / 60).toFixed(1);
          console.log(`\n⏸  Pausa de descanso de ~${min} min (lote de ${TAMANHO_LOTE} concluído)...\n`);
          await esperar(seg * 1000);
        } else {
          const seg = Math.floor(Math.random() * (INTERVALO_MAX - INTERVALO_MIN + 1)) + INTERVALO_MIN;
          console.log(`   aguardando ${seg}s...`);
          await esperar(seg * 1000);
        }
      }
    }

    // salva relatório CSV
    const nomeRel = `relatorio_${alvo}.csv`;
    const csv = relatorio.map(r => r.map(x => `"${String(x).replace(/"/g, '""')}"`).join(',')).join('\n');
    fs.writeFileSync(nomeRel, '\uFEFF' + csv, 'utf8');

    console.log('\n=============================================');
    console.log(`  RESUMO (${alvo})`);
    console.log(`  Enviados: ${enviadosCount} | Falhas: ${falhas} | Fora do WhatsApp: ${foraWpp}`);
    console.log(`  Relatório salvo em: ${nomeRel}`);
    console.log('=============================================\n');

    // encerra com segurança (no Windows o arquivo de sessão às vezes trava;
    // se der erro aqui não tem problema, os envios já foram salvos)
    try { await client.destroy(); } catch (e) {}
    process.exit(0);
  });

  client.on('auth_failure', m => console.error('Falha de autenticação:', m));

  // ignora erros internos de limpeza do whatsapp-web.js (ex: arquivo travado
  // no Windows) que acontecem DEPOIS do envio e não afetam o resultado
  process.on('unhandledRejection', (e) => {
    const msg = (e && e.message) ? e.message : String(e);
    if (/EBUSY|unlink|logout/i.test(msg)) {
      console.log('(aviso interno de limpeza ignorado)');
    } else {
      console.log('Aviso: ' + msg);
    }
  });

  client.initialize();
}

main();
