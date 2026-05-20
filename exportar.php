<?php

require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Chart\Chart;
use PhpOffice\PhpSpreadsheet\Chart\Title;
use PhpOffice\PhpSpreadsheet\Chart\Legend;
use PhpOffice\PhpSpreadsheet\Chart\PlotArea;
use PhpOffice\PhpSpreadsheet\Chart\DataSeries;
use PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues;

$economia = $_POST['economia'];
$payback = $_POST['payback'];
$roi = $_POST['roi'];
$co2 = $_POST['co2'];
$tcoICE = $_POST['tcoICE'];
$tcoEV = $_POST['tcoEV'];
$esg = $_POST['esg'];
$viabilidade = $_POST['viabilidade'];
$cenario = $_POST['cenario'];

$planilha = new Spreadsheet();

$aba = $planilha->getActiveSheet();
$aba->setTitle("Resultado");

$aba->setCellValue('A1','Indicador');
$aba->setCellValue('B1','Valor');

$dados = [

['Economia Anual',$economia],
['Payback (anos)',$payback],
['ROI (%)',$roi],
['CO2 Evitado (t)',$co2],
['TCO ICE',$tcoICE],
['TCO EV',$tcoEV],
['ESG',$esg],
['Viabilidade',$viabilidade],
['Cenário',$cenario]

];

$linha = 2;

foreach($dados as $d){

$aba->setCellValue("A$linha",$d[0]);
$aba->setCellValue("B$linha",$d[1]);

$linha++;

}

/* DADOS DO GRÁFICO */

$aba->setCellValue("D2","ICE");
$aba->setCellValue("D3","EV");

$aba->setCellValue("E2",$tcoICE);
$aba->setCellValue("E3",$tcoEV);

/* CRIA GRÁFICO */

$labels = [

new DataSeriesValues(
'String',
'Resultado!$E$1',
null,
1
)

];

$categorias = [

new DataSeriesValues(
'String',
'Resultado!$D$2:$D$3',
null,
2
)

];

$valores = [

new DataSeriesValues(
'Number',
'Resultado!$E$2:$E$3',
null,
2
)

];

$serie = new DataSeries(

DataSeries::TYPE_BARCHART,
DataSeries::GROUPING_CLUSTERED,

range(0,count($valores)-1),

$labels,
$categorias,
$valores

);

$plot = new PlotArea(
null,
[$serie]
);

$grafico = new Chart(

'grafico_tco',

new Title('TCO ICE x EV'),

new Legend(),

$plot

);

$grafico->setTopLeftPosition('D5');
$grafico->setBottomRightPosition('K20');

$aba->addChart($grafico);

/* DOWNLOAD */

header(
'Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
);

header(
'Content-Disposition: attachment;filename="SIVEF_RESULTADO.xlsx"'
);

header(
'Cache-Control: max-age=0'
);

$writer = new Xlsx($planilha);

$writer->setIncludeCharts(true);

$writer->save('php://output');

exit;