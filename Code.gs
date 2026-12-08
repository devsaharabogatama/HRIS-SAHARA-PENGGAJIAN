function doGet(){return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('Rincian Gaji');}
function include_(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
