// La definición jurídica y visual J1 coincide con la vista privada aprobada.
const PdfPrinter = require('pdfmake');
const {definirPDF, calcular, correoCliente, PREGUNTAS} = require('./motor-prediagnostico-j1');
const printer = new PdfPrinter({
  Helvetica: { normal: 'Helvetica', bold: 'Helvetica-Bold', italics: 'Helvetica-Oblique', bolditalics: 'Helvetica-BoldOblique' },
  Times: { normal: 'Times-Roman', bold: 'Times-Bold', italics: 'Times-Italic', bolditalics: 'Times-BoldItalic' }
});

function generarPDF(datos) {
 const {dd,resultado}=definirPDF(datos);
 if(datos.esPrueba)dd.content.unshift({text:"PRUEBA CON DATOS SINTÉTICOS · SIN VALIDEZ PARA CLIENTES",color:"#9d2525",bold:true,fontSize:8,margin:[0,0,0,8]});
 return new Promise((resolve,reject)=>{
  try {const doc=printer.createPdfKitDocument(dd),chunks=[];doc.on('data',c=>chunks.push(c));doc.on('end',()=>resolve({resultado,buffer:Buffer.concat(chunks)}));doc.on('error',reject);doc.end();}
  catch(e){reject(e);}
 });
}
module.exports={calcular,generarPDF,correoCliente,PREGUNTAS,definirPDF};
