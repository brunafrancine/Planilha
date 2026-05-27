/************************************************************
 SISTEMA NUI - SCRIPT ÚNICO COMPLETO
 CORREÇÃO: ERRO DE SEGMENTAÇÃO NO PDF
************************************************************/


var APP_NUI={


CONFIG:{


ABA_MODELO:"NUI",


LINHA_TITULO:9,
LINHA_INICIO:10,
LINHA_FIM:124,


COLUNA_INICIAL:3, // C
LARGURA_BLOCO:4,


/* título inicia em A130:F130 */
LINHA_GESTAO:130


},


MUNICIPIOS:[


"Alta Floresta d'Oeste",
"Alto Alegre dos Parecis",
"Alto Paraíso",
"Alvorada d'Oeste",
"Ariquemes",
"Buritis",
"Cabixi",
"Cacaulândia",
"Cacoal",
"Campo Novo de Rondônia",
"Candeias do Jamari",
"Castanheiras",
"Cerejeiras",
"Chupinguaia",
"Colorado do Oeste",
"Corumbiara",
"Costa Marques",
"Cujubim",
"Espigão d'Oeste",
"Guajará-Mirim",
"Itapuã do Oeste",
"Jaru",
"Ji-Paraná",
"Machadinho d'Oeste",
"Ministro Andreazza",
"Mirante da Serra",
"Monte Negro",
"Nova Mamoré",
"Nova União",
"Ouro Preto do Oeste",
"Parecis",
"Pimenta Bueno",
"Pimenteiras do Oeste",
"Porto Velho",
"Presidente Médici",
"Rolim de Moura",
"São Miguel do Guaporé",
"Vilhena"


],


LOGO_FILE_ID:"1rVTLRcHSbcuAgpH23WJjHnNE9WQ2TcZw"


};




/************************************************************
MENU
************************************************************/
function onOpen(){


SpreadsheetApp.getUi()


.createMenu("Sistema NUI")


.addItem(
"Instalar Sistema",
"instalarSistema"
)


.addSeparator()


.addItem(
"Criar Município",
"criarMunicipio"
)


.addSeparator()


.addItem(
"Adicionar NUI",
"adicionarNUI"
)


.addItem(
"Excluir NUI",
"excluirNUI"
)


.addSeparator()


.addItem(
"GESTÃO DE NÚCLEOS CADASTRADOS",
"gestaoDeNucleos"
)


.addSeparator()


.addItem(
"RANKING GERAL",
"rankingGeral"
)


.addSeparator()


.addItem(
"Gerar Gráficos",
"gerarGraficos"
)


.addSeparator()


.addItem(
"Exportar Relatório PDF",
"exportarRelatorio"
)



.addToUi();


}




/************************************************************
MODELO
************************************************************/
function obterAbaModelo(){


let ss=
SpreadsheetApp.getActive();


return ss.getSheetByName(
APP_NUI.CONFIG.ABA_MODELO
)||ss.getSheets()[0];


}




/************************************************************
INSTALAR
************************************************************/
function instalarSistema(){


let sh=
obterAbaModelo();


let regra=


SpreadsheetApp
.newDataValidation()
.requireValueInList(
APP_NUI.MUNICIPIOS,
true
)
.build();


sh
.getRange("A1")
.setDataValidation(regra);


SpreadsheetApp
.getUi()
.alert(
"Sistema instalado"
);


}




/************************************************************
CRIAR MUNICÍPIO
************************************************************/
function criarMunicipio(){


let ss=
SpreadsheetApp.getActive();


let modelo=
obterAbaModelo();


let nome=


modelo
.getRange("A1")
.getDisplayValue()
.trim();


if(!nome){


SpreadsheetApp
.getUi()
.alert(
"Selecione um município."
);


return;


}


if(
ss.getSheetByName(nome)
){


SpreadsheetApp
.getUi()
.alert(
"Município já existe"
);


return;


}


modelo
.copyTo(ss)
.setName(nome);


SpreadsheetApp
.getUi()
.alert(
"Município criado."
);


}




/************************************************************
CONTAGEM NÚCLEOS
************************************************************/
function quantidadeNUI(){


let sh=
SpreadsheetApp
.getActiveSheet();


let ultima=
sh.getLastColumn();


let col=
APP_NUI.CONFIG.COLUNA_INICIAL;


let total=0;


while(col<=ultima){


let valor=
sh.getRange(
APP_NUI.CONFIG.LINHA_TITULO,
col
)
.getDisplayValue();


if(!valor){
break;
}


total++;


col+=
APP_NUI.CONFIG.LARGURA_BLOCO;


}


return Math.max(
1,
total
);


}




/************************************************************
RENUMERAR NÚCLEOS
************************************************************/
function renumerarNUI(){


let sh=
SpreadsheetApp
.getActiveSheet();


let total=
quantidadeNUI();


for(
let i=0;
i<total;
i++
){


let col=


APP_NUI.CONFIG.COLUNA_INICIAL+


(
i*
APP_NUI.CONFIG.LARGURA_BLOCO
);


let rg=


sh.getRange(
9,
col,
1,
4
);


try{
rg.breakApart();
}catch(e){}


/* usa C:F modelo */


sh.getRange(
9,
3,
1,
4
)


.copyTo(
rg,
SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
false
);


rg.merge();


rg.setValue(


"Núcleo "+


("0"+(i+1))
.slice(-2)


);


rg.setHorizontalAlignment(
"center"
);


rg.setVerticalAlignment(
"middle");


}


}




/************************************************************
ADICIONAR NUI
************************************************************/
function adicionarNUI(){


let sh=
SpreadsheetApp
.getActiveSheet();


let total=
quantidadeNUI();


let novaColuna=


APP_NUI.CONFIG.COLUNA_INICIAL+


(
total*
APP_NUI.CONFIG.LARGURA_BLOCO
);


/* cria espaço */
sh.insertColumnsBefore(
novaColuna,
4
);


/* copia C9:F124 */


sh.getRange(
9,
3,
116,
4
)


.copyTo(


sh.getRange(
9,
novaColuna,
116,
4
),


SpreadsheetApp
.CopyPasteType
.PASTE_NORMAL,


false


);


SpreadsheetApp.flush();


renumerarNUI();


}




/************************************************************
EXCLUIR NUI
************************************************************/
function excluirNUI(){


let ui=
SpreadsheetApp.getUi();


let n=parseInt(


ui.prompt(
"Número do Núcleo"
)
.getResponseText()


);


if(
!n||
n<=0
)return;


let col=
3+((n-1)*4);


SpreadsheetApp
.getActiveSheet()
.deleteColumns(
col,
4
);


SpreadsheetApp.flush();


renumerarNUI();


}




/************************************************************
GESTÃO DE NÚCLEOS CADASTRADOS
************************************************************/
function gestaoDeNucleos(){


let sh=
SpreadsheetApp.getActiveSheet();


let titulo=
sh.getRange("A130:F130");


try{
titulo.breakApart();
}catch(e){}


titulo.merge();


titulo
.setValue(
"GESTÃO DE NÚCLEOS CADASTRADOS"
)
.setBackground("#B6D7A8")
.setFontColor("#000000")
.setFontWeight("bold")
.setHorizontalAlignment("center")
.setVerticalAlignment("middle");


SpreadsheetApp.flush();


let total=
quantidadeNUI();


let linha=
APP_NUI.CONFIG.LINHA_GESTAO+1;


sh.getRange(
linha,
1,
1000,
8
)
.breakApart()
.clearContent()
.clearFormat();




sh.getRange(
linha,
1,
1,
6
)


.setValues([[


"Núcleo",
"Nome do Núcleo",
"Área",
"Imóveis",
"Pontuação",
"Classificação"


]])


.setBackground("#B7E1CD")
.setFontWeight("bold")
.setHorizontalAlignment("center")
.setVerticalAlignment("middle")


.setBorder(
true,
true,
true,
true,
true,
true
);


linha++;


let inicioDados=
linha;


let totalArea=0;
let totalImoveis=0;
let somaPont=0;


let menor=999999999;
let maior=0;


for(let i=0;i<total;i++){


let col=
3+(i*4);


let nucleo=
sh.getRange(
9,
col
)
.getDisplayValue();


let nome=
sh.getRange(
10,
col
)
.getDisplayValue();


let area=
Number(
sh.getRange(
13,
col
)
.getValue()
)||0;


let imoveis=
Number(
sh.getRange(
14,
col
)
.getValue()
)||0;


let pont=
Number(
sh.getRange(
120,
col+2
)
.getValue()
)||0;


let classe=
sh.getRange(
122,
col+2
)
.getDisplayValue();


totalArea+=area;


totalImoveis+=imoveis;


somaPont+=pont;


if(pont<menor){
menor=pont;
}


if(pont>maior){
maior=pont;
}


sh.getRange(
linha,
1,
1,
6
)


.setValues([[


nucleo,
nome,
area,
imoveis,
pont,
classe


]])


.setBorder(
true,
true,
true,
true,
true,
true
);


linha++;


}


if(total>0){


sh.getRange(
inicioDados,
3,
total,
1
)


.setNumberFormat(
'0,00" m²"'
);


}


linha+=2;


let media=
total
?
somaPont/total
:
0;


sh.getRange(
linha,
1,
6,
2
)


.setValues([


["Quantidade Núcleos",total],


["Média Pontuação",media],


["Menor Pontuação",menor],


["Maior Pontuação",maior],


["Área Total",totalArea],


["Imóveis Total",totalImoveis]


])


.setFontWeight("bold")


.setBorder(
true,
true,
true,
true,
true,
true
);


sh.getRange(
linha+4,
2
)


.setNumberFormat(
'0,00" m²"'
);


SpreadsheetApp.flush();


SpreadsheetApp
.getUi()
.alert(
"Gestão de Núcleos atualizada."
);


}




/************************************************************
RANKING GERAL
Menor pontuação = 1º lugar
Somente aba ativa
Não altera estruturas existentes
************************************************************/
function rankingGeral(){


let sh=
SpreadsheetApp.getActiveSheet();




/************************************************************
LIMPA ÁREA ANTIGA
I130:N
************************************************************/
try{


sh.getRange(
130,
9,
1000,
6
)
.breakApart();


}catch(e){}


sh.getRange(
130,
9,
1000,
6
)
.clearContent()
.clearFormat();




/************************************************************
TÍTULO
I130:N130
************************************************************/
let titulo=
sh.getRange("I130:N130");


try{
titulo.breakApart();
}catch(e){}


titulo
.merge()
.setValue(
"RANKING GERAL"
)
.setBackground("#9FC5E8")
.setFontColor("#000000")
.setFontWeight("bold")
.setHorizontalAlignment("center")
.setVerticalAlignment("middle")
.setBorder(
true,
true,
true,
true,
true,
true
);




/************************************************************
CABEÇALHO
K:M mesclado
************************************************************/
try{
sh.getRange(
"K131:M131"
).breakApart();
}catch(e){}


sh.getRange(
"K131:M131"
).merge();




sh.getRange(
"I131"
).setValue(
"Colocação"
);


sh.getRange(
"J131"
).setValue(
"Núcleo"
);


sh.getRange(
"K131"
).setValue(
"Nome do Núcleo informado pelo Município"
);


sh.getRange(
"N131"
).setValue(
"Pontuação"
);




sh.getRange(
131,
9,
1,
6
)


.setBackground("#CFE2F3")
.setFontWeight("bold")
.setFontColor("#000000")
.setHorizontalAlignment("center")
.setVerticalAlignment("middle")


.setBorder(
true,
true,
true,
true,
true,
true
);




/************************************************************
BUSCA DADOS DA ABA ATIVA
************************************************************/
let total=
quantidadeNUI();


let dados=[];


for(
let i=0;
i<total;
i++
){


let col=
3+(i*4);




let nucleo=
sh.getRange(
9,
col
)
.getDisplayValue();




let nome=
sh.getRange(
10,
col
)
.getDisplayValue();




let pont=
Number(


sh.getRange(
120,
col+2
)
.getValue()


)||0;




if(
!nucleo||
!nome
){
continue;
}




dados.push({


nucleo:nucleo,
nome:nome,
pont:pont


});


}




/************************************************************
MENOR PONTUAÇÃO = 1º LUGAR
************************************************************/
dados.sort(
function(a,b){


return a.pont-b.pont;


}
);




/************************************************************
ESCREVE DADOS
************************************************************/
let linha=132;




for(
let i=0;
i<dados.length;
i++
){


try{


sh.getRange(
"K"+linha+
":M"+linha
)
.breakApart();


}catch(e){}




sh.getRange(
"K"+linha+
":M"+linha
)
.merge();




sh.getRange(
linha,
9
)


.setValue(
(i+1)+"º"
);




sh.getRange(
linha,
10
)


.setValue(
dados[i].nucleo
);




sh.getRange(
linha,
11
)


.setValue(
dados[i].nome
);




sh.getRange(
linha,
14
)


.setValue(
dados[i].pont
);




sh.getRange(
linha,
9,
1,
6
)


.setHorizontalAlignment(
"center"
)


.setVerticalAlignment(
"middle"
)


.setBorder(
true,
true,
true,
true,
true,
true
);


linha++;


}




SpreadsheetApp.flush();


SpreadsheetApp
.getUi()
.alert(
"Ranking Geral atualizado."
);


}


/************************************************************
 GERAR GRÁFICOS - VERSÃO ÚNICA AJUSTADA
************************************************************/
function gerarGraficos() {

  const aba = SpreadsheetApp.getActiveSheet();

  // remove todos os gráficos antigos
  const graficos = aba.getCharts();

  for(let i=0;i<graficos.length;i++){
    aba.removeChart(graficos[i]);
  }

  try{

    criarGraficoPontuacao_(aba);

    criarGraficoRiscos_(aba);

    SpreadsheetApp
      .getUi()
      .alert("Gráficos gerados com sucesso.");

  }catch(erro){

    SpreadsheetApp
      .getUi()
      .alert(
        "Erro: "+erro.message
      );

  }

}


/************************************************************
 GRÁFICO 1
 PONTUAÇÃO FINAL
 Ordena do MENOR para o MAIOR
************************************************************/
function criarGraficoPontuacao_(aba){

  const total = quantidadeNUI();

  let dados = [];

  for(let i=0;i<total;i++){

    let col =
      APP_NUI.CONFIG.COLUNA_INICIAL+
      (i*APP_NUI.CONFIG.LARGURA_BLOCO);

    let nucleo = aba
      .getRange(
        APP_NUI.CONFIG.LINHA_TITULO,
        col
      )
      .getDisplayValue();

    let pont = Number(
      aba.getRange(
        120,
        col+2
      ).getValue()
    );

    if(
      nucleo &&
      !isNaN(pont)
    ){

      dados.push([
        nucleo,
        pont
      ]);

    }

  }


  if(dados.length==0){

      throw new Error(
          "Nenhuma pontuação encontrada."
      );

  }


  dados.sort(
      function(a,b){
        return Number(a[1])-Number(b[1]);
      }
  );


  const linhaAux=1000;
  const colunaAux=40;


  aba.getRange(
      linhaAux,
      colunaAux,
      500,
      2
  ).clearContent();


  aba.getRange(
      linhaAux,
      colunaAux,
      dados.length,
      2
  ).setValues(
      dados
  );


  const range=aba.getRange(
      linhaAux,
      colunaAux,
      dados.length,
      2
  );


  const grafico=aba.newChart()

  .setChartType(
      Charts.ChartType.COLUMN
  )

  .addRange(range)

  .setOption(
      "title",
      "PONTUAÇÃO FINAL"
  )

  .setOption(
      "legend",
      {
          position:"none"
      }
  )

  .setOption(
      "annotations",
      {
          alwaysOutside:true
      }
  )

  .setOption(
      "titleTextStyle",
      {
          bold:true,
          fontSize:18
      }
  )

  .setOption(
      "width",
      750
  )

  .setOption(
      "height",
      380
  )

  .setOption(
      "chartArea",
      {
          left:"10%",
          top:"18%",
          width:"80%",
          height:"62%"
      }
  )

  .setPosition(
      130,
      17,
      0,
      0
  )

  .build();


  aba.insertChart(grafico);

}


/************************************************************
 GRÁFICO 2
 PREDOMINÂNCIA DE FATOR DE RISCOS
************************************************************/
function criarGraficoRiscos_(aba){

  const total = quantidadeNUI();

  let fatores = [];

  for(let i=0;i<total;i++){

    let col =
      APP_NUI.CONFIG.COLUNA_INICIAL+
      (i*APP_NUI.CONFIG.LARGURA_BLOCO);

    let classe = aba
      .getRange(
        122,
        col+2
      )
      .getDisplayValue()
      .trim();

    if(classe){
      fatores.push(classe);
    }

  }


  if(fatores.length==0){

      throw new Error(
          "Nenhum fator encontrado."
      );

  }


  let contagem={};


  fatores.forEach(function(item){

      item=item
          .toString()
          .trim();

      if(!contagem[item]){

          contagem[item]=0;

      }

      contagem[item]++;

  });


  let tabela=[];


  Object.keys(contagem)
  .forEach(function(chave){

      tabela.push([

          chave,
          contagem[chave]

      ]);

  });


  const linhaAux=1000;
  const colunaAux=50;


  aba.getRange(
      linhaAux,
      colunaAux,
      500,
      2
  ).clearContent();


  aba.getRange(
      linhaAux,
      colunaAux,
      tabela.length,
      2
  ).setValues(
      tabela
  );


  const range=aba.getRange(
      linhaAux,
      colunaAux,
      tabela.length,
      2
  );


  const grafico=aba.newChart()

  .setChartType(
      Charts.ChartType.PIE
  )

  .addRange(range)

  .setOption(
      "title",
      "PREDOMINÂNCIA DE FATOR DE RISCOS"
  )

  .setOption(
      "pieSliceText",
      "percentage"
  )

  .setOption(
      "legend",
      {
          position:"bottom",
          alignment:"center"
      }
  )

  .setOption(
      "chartArea",
      {
          left:"10%",
          top:"18%",
          width:"80%",
          height:"58%"
      }
  )

  .setOption(
      "titleTextStyle",
      {
          bold:true,
          fontSize:18
      }
  )

  .setOption(
      "width",
      650
  )

  .setOption(
      "height",
      380
  )

  .setPosition(
      130,
      31,
      0,
      0
  )

  .build();


  aba.insertChart(grafico);

}


/************************************************************ 
PROTEÇÃO AUTOMÁTICA ESPELHO
Preenchido = bloqueado
Vazio = livre
Lista suspensa = livre
************************************************************/
function aplicarProtecaoAutomatica(sheet){

let sh=
sheet||
SpreadsheetApp.getActiveSheet();

let ultimaLinha=
Math.max(
sh.getLastRow(),
300
);

let ultimaColuna=
Math.max(
sh.getLastColumn(),
200
);


/************************************************************
REMOVE PROTEÇÕES ANTIGAS
************************************************************/
sh.getProtections(
SpreadsheetApp.ProtectionType.SHEET
)
.forEach(p=>{
try{
p.remove();
}catch(e){}
});

sh.getProtections(
SpreadsheetApp.ProtectionType.RANGE
)
.forEach(p=>{
try{
p.remove();
}catch(e){}
});


/************************************************************
PROTEGE A ABA
************************************************************/
let protecao=
sh.protect();

protecao.setDescription(
"Sistema NUI - proteção automática"
);

protecao.setWarningOnly(false);


/************************************************************
MANTÉM APENAS PROPRIETÁRIO
************************************************************/
let usuario=
Session.getEffectiveUser();

try{

let editores=
protecao.getEditors();

if(editores.length){
protecao.removeEditors(
editores
);
}

protecao.addEditor(
usuario
);

}catch(e){}


if(
protecao.canDomainEdit()
){
protecao.setDomainEdit(
false
);
}


/************************************************************
LOCALIZA CÉLULAS LIVRES
(vazias ou listas)
************************************************************/
let rg=
sh.getRange(
1,
1,
ultimaLinha,
ultimaColuna
);

let valores=
rg.getDisplayValues();

let regras=
rg.getDataValidations();

let livres=[];


for(
let l=0;
l<ultimaLinha;
l++
)
{

let inicio=null;

for(
let c=0;
c<ultimaColuna;
c++
)
{

let vazio=
valores[l][c]==="";

let lista=
regras[l][c]!=null;

let liberar=
vazio||lista;


/************************************************************
AGRUPA INTERVALOS CONTÍGUOS
************************************************************/
if(
liberar&&inicio===null
){
inicio=c+1;
}

if(
(!liberar||c===ultimaColuna-1)
&&inicio!==null
){

let fim=
liberar&&c===ultimaColuna-1
?
c+1
:
c;

livres.push(

sh.getRange(
l+1,
inicio,
1,
fim-inicio+1
)

);

inicio=null;

}

}

}


/************************************************************
APLICA ÁREAS LIVRES
************************************************************/
if(
livres.length
){

protecao.setUnprotectedRanges(
livres
);

}

SpreadsheetApp.flush();

}



/************************************************************
 EXPORTAR RELATÓRIO PDF
 TABELAS EM PÁGINAS PRÓPRIAS + GRÁFICOS SEM CORTE + MARGENS A4
************************************************************/

function exportarRelatorio(){

let ssOrigem=null;
let ssTemp=null;
let avisoLogo="";
let avisos=[];

try{

ssOrigem=
SpreadsheetApp.getActiveSpreadsheet();

const abaOrigem=
ssOrigem.getActiveSheet();

const nomeMunicipio=
abaOrigem.getName();

if(nomeMunicipio=="NUI"){

SpreadsheetApp
.getUi()
.alert(
"Abra uma aba de município."
);

return;

}

/************************************************
CRIA ARQUIVO TEMPORÁRIO FORA DA PLANILHA ORIGINAL
Cada bloco fica em aba própria para forçar quebra apenas entre tipos.
************************************************/

ssTemp=
SpreadsheetApp.create(
"TMP_PDF_NUI_"+
nomeMunicipio+
"_"+
Date.now()
);

const logoInfo=
obterLogoBlobRelatorioPDF_();

if(!logoInfo.encontrada){

avisoLogo=
"Logo não encontrada no Google Drive. PDF gerado sem imagem.";

Logger.log(
avisoLogo+
" Detalhe: "+
logoInfo.erro
);

}

let estado={
ss:ssTemp,
nomeMunicipio:nomeMunicipio,
logoBlob:logoInfo.blob,
paginas:[],
numeroPagina:0
};

/************************************************
GESTÃO DE NÚCLEOS CADASTRADOS
Tabela inteira em uma página/aba própria.
************************************************/

const alturaGestao=
calcularAlturaBlocoRelatorioPDF_(
abaOrigem,
130,
1,
500,
6
);

if(
alturaGestao<=0
){

throw new Error(
"A tabela de Gestão de Núcleos não foi encontrada. Execute a função GESTÃO DE NÚCLEOS CADASTRADOS antes de exportar."
);

}

adicionarTabelaUnicaPDF_(
estado,
abaOrigem,
130,
1,
alturaGestao,
6,
"GESTAO"
);

/************************************************
RANKING GERAL
Tabela inteira em uma página/aba própria.
************************************************/

const alturaRanking=
calcularAlturaBlocoRelatorioPDF_(
abaOrigem,
130,
9,
500,
6
);

if(
alturaRanking<=0
){

throw new Error(
"A tabela de Ranking Geral não foi encontrada. Execute a função RANKING GERAL antes de exportar."
);

}

adicionarTabelaUnicaPDF_(
estado,
abaOrigem,
130,
9,
alturaRanking,
6,
"RANKING"
);

/************************************************
GRÁFICOS
Recriados no arquivo temporário para garantir que apareçam no PDF.
Cada gráfico fica em página própria para não ser cortado ao meio.
************************************************/

const dadosPontuacao=
obterDadosPontuacaoRelatorioPDF_(
abaOrigem
);

if(
dadosPontuacao.length>0
){

adicionarGraficoPontuacaoPaginaPDF_(
estado,
dadosPontuacao
);

}else{

avisos.push(
"Gráfico de Pontuação Final não gerado: nenhuma pontuação encontrada."
);

Logger.log(
"Gráfico de Pontuação Final não gerado: nenhuma pontuação encontrada."
);

}

const dadosRiscos=
obterDadosRiscosRelatorioPDF_(
abaOrigem
);

if(
dadosRiscos.length>0
){

adicionarGraficoRiscosPaginaPDF_(
estado,
dadosRiscos
);

}else{

avisos.push(
"Gráfico de Predominância de Fator de Riscos não gerado: nenhum fator encontrado."
);

Logger.log(
"Gráfico de Predominância de Fator de Riscos não gerado: nenhum fator encontrado."
);

}

SpreadsheetApp.flush();

Utilities.sleep(
8000
);

/************************************************
EXPORTAÇÃO PDF
A4 retrato, margens de 2,54 cm, cabeçalho/rodapé 1,27 cm.
************************************************/

const response=
baixarPDFPlanilhaRelatorio_(
ssTemp.getId()
);

const arquivo=
DriveApp.createFile(

response
.getBlob()
.setName(
nomeMunicipio+
".pdf"
)

);

let mensagem=
"PDF salvo:\n\n"+
arquivo.getUrl();

if(avisoLogo){

mensagem=
avisoLogo+
"\n\n"+
mensagem;

}

if(avisos.length){

mensagem+=
"\n\nAvisos:\n"+
avisos.join("\n");

}

SpreadsheetApp
.getUi()
.alert(
mensagem
);

}
catch(e){

SpreadsheetApp
.getUi()
.alert(
"Erro:\n\n"+
e.message
);

Logger.log(e);

}
finally{

if(
ssTemp
){

try{

DriveApp
.getFileById(
ssTemp.getId()
)
.setTrashed(
true
);

}catch(e){

Logger.log(
"Não foi possível remover o arquivo temporário do PDF: "+
e.message
);

}

}

}

}


/************************************************************
 BAIXA PDF DO RELATÓRIO COMPLETO
 Exporta todas as abas visíveis do arquivo temporário.
 Margens convertidas para polegadas:
 Laterais 0,5 cm = 0,20 pol.
 Superior/inferior 1,0 cm = 0,39 pol.
************************************************************/
function baixarPDFPlanilhaRelatorio_(spreadsheetId){

const url=
"https://docs.google.com/spreadsheets/d/"+
spreadsheetId+
"/export?format=pdf"+
"&size=A4"+
"&portrait=true"+
"&fitw=true"+
"&scale=4"+
"&sheetnames=false"+
"&printtitle=false"+
"&gridlines=false"+
"&pagenumbers=true"+
"&pagenum=CENTER"+
"&fzr=false"+
"&horizontal_alignment=CENTER"+
"&vertical_alignment=TOP"+
"&top_margin=0.39"+
"&bottom_margin=0.39"+
"&left_margin=0.20"+
"&right_margin=0.20"+
"&header_margin=0.12"+
"&footer_margin=0.12";

const response=
UrlFetchApp.fetch(

url,

{
headers:{
Authorization:
"Bearer "+
ScriptApp.getOAuthToken()
},
muteHttpExceptions:true
}

);

const codigo=
response.getResponseCode();

const headers=
response.getHeaders();

const tipo=
String(
headers["Content-Type"]||
headers["content-type"]||
""
)
.toLowerCase();

if(
codigo!=200||
tipo.indexOf("pdf")<0
){

Logger.log(
"Falha na exportação PDF. Código: "+
codigo+
" Tipo: "+
tipo+
" Resposta: "+
response.getContentText().substring(0,1000)
);

throw new Error(
"Falha temporária do Google Sheets ao gerar o PDF. Tente novamente. Se persistir, gere primeiro Gestão, Ranking e Gráficos e depois exporte o relatório."
);

}

return response;

}


/************************************************************
 ADICIONA TABELA EM PÁGINA ÚNICA
 Não divide a tabela. A quebra ocorre apenas entre tipos de conteúdo.
************************************************************/
function adicionarTabelaUnicaPDF_(estado,fonte,linhaOrigem,colunaOrigem,alturaTotal,colunas,nomeAba){

let pagina=
criarPaginaRelatorioPDF_(
estado,
colunas,
nomeAba
);

const cfg=
PDF_CONFIG_RELATORIO_();

copiarLinhasRelatorioPDF_(
fonte,
pagina,
linhaOrigem,
colunaOrigem,
alturaTotal,
colunas,
cfg.LINHA_CONTEUDO,
1
);

ajustarLarguraTabelaParaMargemPDF_(
pagina,
1,
colunas,
cfg.LARGURA_TABELA_UTIL_PX
);

const ultimaLinhaConteudo=
cfg.LINHA_CONTEUDO+
alturaTotal-
1;

finalizarPaginaRelatorioPDF_(
pagina,
estado.numeroPagina,
pagina.getLastColumn(),
ultimaLinhaConteudo
);

}


/************************************************************
 ADICIONA GRÁFICO DE PONTUAÇÃO EM PÁGINA PRÓPRIA
************************************************************/
function adicionarGraficoPontuacaoPaginaPDF_(estado,dados){

let pagina=
criarPaginaRelatorioPDF_(
estado,
10,
"GRAFICO_PONTUACAO"
);

const cfg=
PDF_CONFIG_RELATORIO_();

const colunaDados=12;

if(
pagina.getMaxColumns()<colunaDados+1
){

pagina.insertColumnsAfter(
pagina.getMaxColumns(),
colunaDados+1-pagina.getMaxColumns()
);

}

let tabela=[
[
"Núcleo",
"Pontuação"
]
];

for(let i=0;i<dados.length;i++){

tabela.push(
dados[i]
);

}

pagina.getRange(
1,
colunaDados,
tabela.length,
2
)
.setValues(
tabela
);

pagina.getRange(
2,
colunaDados+1,
Math.max(1,tabela.length-1),
1
)
.setNumberFormat(
"0.00"
);

const range=
pagina.getRange(
1,
colunaDados,
tabela.length,
2
);

const grafico=
pagina.newChart()

.setChartType(
Charts.ChartType.COLUMN
)

.addRange(
range
)

.setNumHeaders(
1
)

.setOption(
"title",
"PONTUAÇÃO FINAL"
)

.setOption(
"legend",
{
position:"none"
}
)

.setOption(
"titleTextStyle",
{
bold:true,
fontSize:18
}
)

.setOption(
"width",
640
)

.setOption(
"height",
410
)

.setOption(
"chartArea",
{
left:"10%",
top:"18%",
width:"80%",
height:"62%"
}
)

.setPosition(
cfg.LINHA_CONTEUDO,
1,
0,
0
)

.build();

pagina.insertChart(
grafico
);

SpreadsheetApp.flush();

try{

pagina.hideColumns(
colunaDados,
2
);

}catch(e){}

finalizarPaginaRelatorioPDF_(
pagina,
estado.numeroPagina,
colunaDados+1,
cfg.LINHA_CONTEUDO+25
);

}


/************************************************************
 ADICIONA GRÁFICO DE PIZZA EM PÁGINA PRÓPRIA
************************************************************/
function adicionarGraficoRiscosPaginaPDF_(estado,dados){

let pagina=
criarPaginaRelatorioPDF_(
estado,
10,
"GRAFICO_RISCOS"
);

const cfg=
PDF_CONFIG_RELATORIO_();

const colunaDados=12;

if(
pagina.getMaxColumns()<colunaDados+1
){

pagina.insertColumnsAfter(
pagina.getMaxColumns(),
colunaDados+1-pagina.getMaxColumns()
);

}

let tabela=[
[
"Fator",
"Quantidade"
]
];

for(let i=0;i<dados.length;i++){

tabela.push(
dados[i]
);

}

pagina.getRange(
1,
colunaDados,
tabela.length,
2
)
.setValues(
tabela
);

pagina.getRange(
2,
colunaDados+1,
Math.max(1,tabela.length-1),
1
)
.setNumberFormat(
"0"
);

const range=
pagina.getRange(
1,
colunaDados,
tabela.length,
2
);

const grafico=
pagina.newChart()

.setChartType(
Charts.ChartType.PIE
)

.addRange(
range
)

.setNumHeaders(
1
)

.setOption(
"title",
"PREDOMINÂNCIA DE FATOR DE RISCOS"
)

.setOption(
"pieSliceText",
"percentage"
)

.setOption(
"legend",
{
position:"bottom",
alignment:"center"
}
)

.setOption(
"titleTextStyle",
{
bold:true,
fontSize:18
}
)

.setOption(
"width",
640
)

.setOption(
"height",
410
)

.setOption(
"chartArea",
{
left:"10%",
top:"18%",
width:"80%",
height:"58%"
}
)

.setPosition(
cfg.LINHA_CONTEUDO,
1,
0,
0
)

.build();

pagina.insertChart(
grafico
);

SpreadsheetApp.flush();

try{

pagina.hideColumns(
colunaDados,
2
);

}catch(e){}

finalizarPaginaRelatorioPDF_(
pagina,
estado.numeroPagina,
colunaDados+1,
cfg.LINHA_CONTEUDO+25
);

}


/************************************************************
 OBTÉM DADOS DO GRÁFICO DE PONTUAÇÃO
************************************************************/
function obterDadosPontuacaoRelatorioPDF_(aba){

const total=
quantidadeNUIEmAbaRelatorioPDF_(
aba
);

let dados=[];

for(let i=0;i<total;i++){

let col=
APP_NUI.CONFIG.COLUNA_INICIAL+
(i*APP_NUI.CONFIG.LARGURA_BLOCO);

let nucleo=
aba.getRange(
APP_NUI.CONFIG.LINHA_TITULO,
col
)
.getDisplayValue();

let pont=
Number(
aba.getRange(
120,
col+2
)
.getValue()
);

if(
nucleo&&
!isNaN(pont)
){

dados.push([
nucleo,
pont
]);

}

}

dados.sort(
function(a,b){
return Number(a[1])-Number(b[1]);
}
);

return dados;

}


/************************************************************
 OBTÉM DADOS DO GRÁFICO DE RISCOS
************************************************************/
function obterDadosRiscosRelatorioPDF_(aba){

const total=
quantidadeNUIEmAbaRelatorioPDF_(
aba
);

let contagem={};

for(let i=0;i<total;i++){

let col=
APP_NUI.CONFIG.COLUNA_INICIAL+
(i*APP_NUI.CONFIG.LARGURA_BLOCO);

let classe=
aba.getRange(
122,
col+2
)
.getDisplayValue()
.trim();

if(classe){

if(!contagem[classe]){
contagem[classe]=0;
}

contagem[classe]++;

}

}

let tabela=[];

Object.keys(contagem)
.forEach(function(chave){

tabela.push([
chave,
contagem[chave]
]);

});

return tabela;

}


/************************************************************
 CONTAGEM DE NÚCLEOS EM ABA ESPECÍFICA
************************************************************/
function quantidadeNUIEmAbaRelatorioPDF_(sh){

let ultima=
sh.getLastColumn();

let col=
APP_NUI.CONFIG.COLUNA_INICIAL;

let total=0;

while(col<=ultima){

let valor=
sh.getRange(
APP_NUI.CONFIG.LINHA_TITULO,
col
)
.getDisplayValue();

if(!valor){
break;
}

total++;

col+=
APP_NUI.CONFIG.LARGURA_BLOCO;

}

return Math.max(
1,
total
);

}


/************************************************************
 CRIA UMA PÁGINA/ABA DO PDF
************************************************************/
function criarPaginaRelatorioPDF_(estado,colunasConteudo,nomeAba){

let cfg=
PDF_CONFIG_RELATORIO_();

estado.numeroPagina++;

let totalColunas=Math.max(
cfg.COLUNAS_MINIMAS,
colunasConteudo+2
);

let sheet;

if(
estado.paginas.length==0
){

sheet=
estado.ss.getSheets()[0];

sheet.setName(
nomeAba+
"_"+
formatarNumeroPaginaRelatorio_(
estado.numeroPagina
)
);

}else{

sheet=
estado.ss.insertSheet(
nomeAba+
"_"+
formatarNumeroPaginaRelatorio_(
estado.numeroPagina
)
);

}

estado.paginas.push(
sheet
);

try{
sheet.setHiddenGridlines(true);
}catch(e){}

if(sheet.getMaxColumns()<totalColunas){

sheet.insertColumnsAfter(
sheet.getMaxColumns(),
totalColunas-sheet.getMaxColumns()
);

}

if(sheet.getMaxRows()<cfg.LINHAS_MINIMAS){

sheet.insertRowsAfter(
sheet.getMaxRows(),
cfg.LINHAS_MINIMAS-sheet.getMaxRows()
);

}

sheet.getRange(
1,
1,
sheet.getMaxRows(),
sheet.getMaxColumns()
)
.clearContent()
.clearFormat();

for(let c=1;c<=totalColunas;c++){

try{

sheet.setColumnWidth(
c,
70
);

}catch(e){}

}

/************************************************
CABEÇALHO
************************************************/

sheet.getRange(
1,
1,
cfg.LINHAS_CABECALHO,
totalColunas
)
.setBackground("#F2F2F2")
.setBorder(
false,
false,
true,
false,
false,
false,
"#D9D9D9",
SpreadsheetApp.BorderStyle.SOLID
);

sheet.getRange(
1,
1,
cfg.LINHAS_CABECALHO,
totalColunas-1
)
.merge()
.setValue(
"RELATÓRIO CONSOLIDADO – "+
estado.nomeMunicipio
)
.setFontColor("#000000")
.setFontWeight("bold")
.setFontSize(14)
.setHorizontalAlignment("center")
.setVerticalAlignment("middle")
.setWrap(true);

for(let r=1;r<=cfg.LINHAS_CABECALHO;r++){

sheet.setRowHeight(
r,
32
);

}

sheet.setRowHeight(
cfg.LINHA_ESPACO,
12
);

try{

sheet.setColumnWidth(
totalColunas,
cfg.LARGURA_COLUNA_LOGO_PX
);

if(
estado.logoBlob
){

const imagem=
sheet.insertImage(
estado.logoBlob,
totalColunas,
1
);

/************************************************
Logo no cabeçalho superior do relatório.
A imagem é reduzida proporcionalmente para caber no espaço reservado,
sem distorção horizontal/vertical.
************************************************/

ajustarLogoProporcionalRelatorioPDF_(
imagem,
cfg.LOGO_MAX_LARGURA_PX,
cfg.LOGO_MAX_ALTURA_PX
);

}

}catch(e){

Logger.log(
"Logo não inserida no cabeçalho da página "+
estado.numeroPagina+
": "+
e.message
);

}

return sheet;

}


/************************************************************
 AJUSTA LOGO PROPORCIONALMENTE NO CABEÇALHO
************************************************************/
function ajustarLogoProporcionalRelatorioPDF_(imagem,maxLargura,maxAltura){

try{

let largura=0;
let altura=0;

try{
largura=Number(imagem.getWidth())||0;
}catch(e){}

try{
altura=Number(imagem.getHeight())||0;
}catch(e){}

if(
!largura||
!altura
){

imagem.setWidth(
maxLargura
);

return;

}

let fator=Math.min(
maxLargura/largura,
maxAltura/altura,
1
);

imagem.setWidth(
Math.max(1,Math.floor(largura*fator))
);

imagem.setHeight(
Math.max(1,Math.floor(altura*fator))
);

}catch(e){

try{

imagem.setWidth(
maxLargura
);

}catch(erro){}

}

}


/************************************************************
 FINALIZA PÁGINA COM RODAPÉ MANUAL E LIMITA ÁREA IMPRESSA
************************************************************/
function finalizarPaginaRelatorioPDF_(sheet,numeroPagina,totalColunas,ultimaLinhaConteudo){

const cfg=
PDF_CONFIG_RELATORIO_();

const linhaRodape=Math.max(
ultimaLinhaConteudo+2,
cfg.LINHA_RODAPE_MINIMA
);

if(sheet.getMaxRows()<linhaRodape){

sheet.insertRowsAfter(
sheet.getMaxRows(),
linhaRodape-sheet.getMaxRows()
);

}

/************************************************
Paginação dupla de segurança:
1) o exportador recebe pagenum=CENTER;
2) a própria aba recebe um rodapé manual, para aparecer mesmo
   quando o Google Sheets ignora a paginação nativa do exportador.
************************************************/
let rodape=sheet.getRange(
linhaRodape,
1,
1,
totalColunas
);

try{
rodape.breakApart();
}catch(e){}

rodape
.clearContent()
.clearFormat()
.merge()
.setValue(
"Página "+
formatarNumeroPaginaRelatorio_(
numeroPagina
)
)
.setFontSize(8)
.setFontColor("#666666")
.setHorizontalAlignment("center")
.setVerticalAlignment("middle");

sheet.setRowHeight(
linhaRodape,
20
);

/************************************************
Limita linhas e colunas para o exportador não criar páginas vazias.
************************************************/

try{

if(sheet.getMaxRows()>linhaRodape){

sheet.deleteRows(
linhaRodape+1,
sheet.getMaxRows()-linhaRodape
);

}

}catch(e){}

try{

if(sheet.getMaxColumns()>totalColunas){

sheet.deleteColumns(
totalColunas+1,
sheet.getMaxColumns()-totalColunas
);

}

}catch(e){}

}


/************************************************************
 COPIA LINHAS COM FORMATAÇÃO ORIGINAL
 CORREÇÃO: não usa PASTE_NORMAL para evitar erro de segmentação.
 O Google Sheets pode tentar copiar segmentadores/filtros junto com o bloco.
 Aqui copiamos somente valores visíveis, formatação, mesclagens,
 larguras e alturas necessárias ao PDF.
************************************************************/
function copiarLinhasRelatorioPDF_(origem,destino,linhaOrigem,colunaOrigem,linhas,colunas,linhaDestino,colunaDestino){

const rgOrigem=
origem.getRange(
linhaOrigem,
colunaOrigem,
linhas,
colunas
);

const rgDestino=
destino.getRange(
linhaDestino,
colunaDestino,
linhas,
colunas
);

/************************************************
Limpa o destino sem copiar objetos de segmentação.
************************************************/
try{
rgDestino.breakApart();
}catch(e){}

rgDestino.clearContent();

/************************************************
Copia o que aparece na tela, não as fórmulas/objetos.
Isso deixa o relatório estático e evita vínculo com outra aba.
************************************************/
rgDestino.setValues(
rgOrigem.getDisplayValues()
);

/************************************************
Copia a formatação sem PASTE_NORMAL.
copyFormatToRange não leva segmentadores/gráficos/objetos.
************************************************/
try{

rgOrigem.copyFormatToRange(

destino,
colunaDestino,
colunaDestino+colunas-1,
linhaDestino,
linhaDestino+linhas-1

);

}catch(e){

/************************************************
Fallback manual, caso o Google falhe ao copiar formato.
************************************************/
try{ rgDestino.setBackgrounds(rgOrigem.getBackgrounds()); }catch(ee){}
try{ rgDestino.setFontColors(rgOrigem.getFontColors()); }catch(ee){}
try{ rgDestino.setFontFamilies(rgOrigem.getFontFamilies()); }catch(ee){}
try{ rgDestino.setFontSizes(rgOrigem.getFontSizes()); }catch(ee){}
try{ rgDestino.setFontWeights(rgOrigem.getFontWeights()); }catch(ee){}
try{ rgDestino.setFontStyles(rgOrigem.getFontStyles()); }catch(ee){}
try{ rgDestino.setHorizontalAlignments(rgOrigem.getHorizontalAlignments()); }catch(ee){}
try{ rgDestino.setVerticalAlignments(rgOrigem.getVerticalAlignments()); }catch(ee){}
try{ rgDestino.setWraps(rgOrigem.getWraps()); }catch(ee){}
try{ rgDestino.setNumberFormats(rgOrigem.getNumberFormats()); }catch(ee){}

}

/************************************************
Replica mesclagens existentes dentro do bloco copiado.
Necessário para títulos e cabeçalhos do relatório.
************************************************/
try{

const mesclagens=
rgOrigem.getMergedRanges();

for(let i=0;i<mesclagens.length;i++){

let m=mesclagens[i];

let relLinha=
m.getRow()-linhaOrigem;

let relColuna=
m.getColumn()-colunaOrigem;

let qtdLinhas=
m.getNumRows();

let qtdColunas=
m.getNumColumns();

if(
relLinha>=0&&
relColuna>=0&&
relLinha+qtdLinhas<=linhas&&
relColuna+qtdColunas<=colunas
){

try{

destino.getRange(
linhaDestino+relLinha,
colunaDestino+relColuna,
qtdLinhas,
qtdColunas
).merge();

}catch(e){}

}

}

}catch(e){}

/************************************************
Garante linhas visíveis nas tabelas exportadas.
Algumas cópias de formato do Sheets não preservam bordas no PDF,
por isso a borda é aplicada explicitamente no bloco final.
************************************************/
try{

rgDestino.setBorder(
true,
true,
true,
true,
true,
true,
"#000000",
SpreadsheetApp.BorderStyle.SOLID
);

}catch(e){}

/************************************************
Mantém alturas das linhas.
************************************************/
for(let r=0;r<linhas;r++){

try{

destino.setRowHeight(
linhaDestino+r,
origem.getRowHeight(
linhaOrigem+r
)
);

}catch(e){}

}

/************************************************
Mantém larguras das colunas.
************************************************/
for(let c=0;c<colunas;c++){

try{

destino.setColumnWidth(
colunaDestino+c,
origem.getColumnWidth(
colunaOrigem+c
)
);

}catch(e){}

}

}


/************************************************************
 AJUSTA LARGURA DA TABELA À ÁREA ÚTIL DA FOLHA
 Mantém proporção entre colunas.
************************************************************/
function ajustarLarguraTabelaParaMargemPDF_(sheet,colunaInicial,colunas,larguraMaximaPx){

let larguraAtual=0;

for(let c=0;c<colunas;c++){

try{

larguraAtual+=sheet.getColumnWidth(
colunaInicial+c
);

}catch(e){}

}

if(
larguraAtual<=0||
larguraAtual<=larguraMaximaPx
){
return;
}

let fator=
larguraMaximaPx/
larguraAtual;

for(let c=0;c<colunas;c++){

try{

let largura=
sheet.getColumnWidth(
colunaInicial+c
);

sheet.setColumnWidth(
colunaInicial+c,
Math.max(
45,
Math.floor(largura*fator)
)
);

}catch(e){}

}

}


/************************************************************
 CALCULA ALTURA REAL DO BLOCO A SER REPLICADO
************************************************************/
function calcularAlturaBlocoRelatorioPDF_(sheet,linha,coluna,maxLinhas,maxColunas){

const valores=
sheet.getRange(
linha,
coluna,
maxLinhas,
maxColunas
)
.getDisplayValues();

let ultimo=-1;

for(let l=0;l<valores.length;l++){

let temConteudo=false;

for(let c=0;c<valores[l].length;c++){

if(
String(
valores[l][c]
).trim()!==""
){

temConteudo=true;
break;

}

}

if(temConteudo){
ultimo=l;
}

}

return ultimo+1;

}


/************************************************************
 OBTÉM LOGO DO RELATÓRIO
************************************************************/
function obterLogoBlobRelatorioPDF_(){

try{

let id=
APP_NUI.LOGO_FILE_ID||
"1rVTLRcHSbcuAgpH23WJjHnNE9WQ2TcZw";

id=extrairIdDrive_(
id
);

const blob=
DriveApp
.getFileById(
id
)
.getBlob();

return {
encontrada:true,
blob:blob,
erro:""
};

}catch(e){

return {
encontrada:false,
blob:null,
erro:e.message
};

}

}


/************************************************************
 EXTRAI ID DO GOOGLE DRIVE
************************************************************/
function extrairIdDrive_(valor){

valor=
String(valor||"").trim();

let match=
valor.match(/\/d\/([a-zA-Z0-9_-]+)/);

if(match&&match[1]){
return match[1];
}

match=
valor.match(/[?&]id=([a-zA-Z0-9_-]+)/);

if(match&&match[1]){
return match[1];
}

return valor;

}


/************************************************************
 CONFIGURAÇÃO VISUAL DO RELATÓRIO PDF
************************************************************/
function PDF_CONFIG_RELATORIO_(){

return {
LINHAS_CABECALHO:4,
LINHA_ESPACO:5,
LINHA_CONTEUDO:6,
LINHA_RODAPE_MINIMA:44,
LINHAS_MINIMAS:46,
COLUNAS_MINIMAS:8,
LARGURA_TABELA_UTIL_PX:760,
LARGURA_COLUNA_LOGO_PX:95,
LOGO_MAX_LARGURA_PX:82,
LOGO_MAX_ALTURA_PX:82
};

}


/************************************************************
 FORMATA NÚMERO DA PÁGINA
************************************************************/
function formatarNumeroPaginaRelatorio_(numero){

return (
"0"+
numero
).slice(-2);

}
