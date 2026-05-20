<?php

require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;

// 1. LEITURA DOS POST
$veiculos = $_POST['veiculos'];
$km = $_POST['km'];
$consumoICE = $_POST['consumo_ice'];
$combustivel = $_POST['combustivel'];
$manutencaoICE = $_POST['manutencao_ice'];
$consumoEV = $_POST['consumo_ev'];
$energia = $_POST['energia'];
$manutencaoEV = $_POST['manutencao_ev'];
$valorEV = $_POST['valor_ev'];
$valorICE = $_POST['valor_ice'];
$cenario = $_POST['cenario'] ?? 'moderado';
$qtdCarregadores = $_POST['qtd_carregadores'];
$custoCarregador = $_POST['custo_carregador'];
$potenciaCarregador = $_POST['potencia_carregador'];
$horasRecarga =
    (float) ($_POST['horas_recarga'] ?? 8);

$capacidadeRede =
    (float) ($_POST['capacidade_rede'] ?? 100);
$idadeFreota = (float) $_POST['idade_frota'];
$categoria = $_POST['categoria'];
$disponibilidade = (float) $_POST['disponibilidade'] / 100;

// 2. AJUSTES DE FROTA
$km = $km * $disponibilidade;
$fatorCategoria = ['leve' => 1.0, 'medio' => 1.2, 'pesado' => 1.5];
$consumoICE = $consumoICE * ($fatorCategoria[$categoria] ?? 1.0);
if ($idadeFreota > 5) {
    $manutencaoICE = $manutencaoICE * (1 + ($idadeFreota - 5) * 0.05);
}

// 3. AJUSTES DE CENÁRIO
if ($cenario === 'conservador') {
    $combustivel = $combustivel * 0.90;
    $energia = $energia * 1.10;
    $manutencaoICE = $manutencaoICE * 0.95;
} elseif ($cenario === 'agressivo') {
    $combustivel = $combustivel * 1.15;
    $energia = $energia * 0.90;
    $manutencaoICE = $manutencaoICE * 1.10;
}

/* CARREGA PLANILHA */
$planilha = IOFactory::load("SIVEF_MVP.xlsx");
$entrada = $planilha->getSheetByName("ENTRADA");

/* INPUTS */
$entrada->setCellValue("B1", $veiculos);
$entrada->setCellValue("B2", $km);
$entrada->setCellValue("B3", $consumoICE);
$entrada->setCellValue("B4", $combustivel);
$entrada->setCellValue("B5", $manutencaoICE);
$entrada->setCellValue("B6", $consumoEV);
$entrada->setCellValue("B7", $energia);
$entrada->setCellValue("B8", $manutencaoEV);
$entrada->setCellValue("B9", $valorEV);
$entrada->setCellValue("B10", $valorICE);

/* INFRAESTRUTURA */
$infra = $planilha->getSheetByName("INFRAESTRUTURA");
$infra->setCellValue("B1", $qtdCarregadores);
$infra->setCellValue("B2", $custoCarregador);
$infra->setCellValue("B3", $potenciaCarregador);
$infra->setCellValue(
    "B7",
    $horasRecarga
);

$infra->setCellValue(
    "B8",
    $capacidadeRede
);

/* CALCULOS (SEM SALVAR ARQUIVO) */
$calculos = $planilha->getSheetByName("CALCULOS");

$economia = $calculos->getCell("B4")->getCalculatedValue();
$payback = $calculos->getCell("B6")->getCalculatedValue();
$custoICE = $calculos->getCell("B2")->getCalculatedValue();
$custoEV = $calculos->getCell("B3")->getCalculatedValue();
$co2 = $calculos->getCell("B15")->getCalculatedValue();
$tcoICE = $calculos->getCell("B35")->getCalculatedValue();
$tcoEV = $calculos->getCell("B36")->getCalculatedValue();
$roi = $calculos->getCell("B38")->getCalculatedValue();
$custoKmICE = $calculos->getCell("B39")->getCalculatedValue();
$custoKmEV = $calculos->getCell("B40")->getCalculatedValue();
$esg = $calculos->getCell("B43")->getCalculatedValue();
$viabilidade = $calculos->getCell("B44")->getCalculatedValue();
$investInfra = $infra->getCell("B4")->getCalculatedValue();
$demandaEnergia = $infra->getCell("B5")->getCalculatedValue();
$custoEnergiaMes = $infra->getCell("B6")->getCalculatedValue();
$capacidadeStatus =
    $infra
        ->getCell("B10")
        ->getCalculatedValue();
function calcularCenario(
    $cenario,
    $combustivel,
    $energia,
    $manutencaoICE,
    $economiaBase
) {

    if ($cenario === "conservador") {

        $combustivel *= 0.90;
        $energia *= 1.10;
        $manutencaoICE *= 0.95;

    } elseif ($cenario === "agressivo") {

        $combustivel *= 1.15;
        $energia *= 0.90;
        $manutencaoICE *= 1.10;

    }

    $fator =

        ($combustivel / $energia);

    return round(
        $economiaBase *
        ($fator / 5),
        2
    );

}

$economiaConservador =
    calcularCenario(
        'conservador',
        $combustivel,
        $energia,
        $manutencaoICE,
        $economia
    );

$economiaModerado =
    $economia;

$economiaAgressivo =
    calcularCenario(
        'agressivo',
        $combustivel,
        $energia,
        $manutencaoICE,
        $economia
    );

?>

<!DOCTYPE html>
<html lang="pt-BR">

<head>
    <meta charset="UTF-8">
    <title>Resultado</title>
    <link rel="stylesheet" href="style.css">
</head>

<body>
    <div style="text-align:center; margin-top:30px;">

        <form action="exportar.php" method="POST">

            <input type="hidden" name="economia" value="<?= $economia ?>">

            <input type="hidden" name="payback" value="<?= $payback ?>">

            <input type="hidden" name="roi" value="<?= $roi ?>">

            <input type="hidden" name="co2" value="<?= $co2 ?>">

            <input type="hidden" name="tcoICE" value="<?= $tcoICE ?>">

            <input type="hidden" name="tcoEV" value="<?= $tcoEV ?>">

            <input type="hidden" name="esg" value="<?= $esg ?>">

            <input type="hidden" name="viabilidade" value="<?= $viabilidade ?>">

            <input type="hidden" name="cenario" value="<?= htmlspecialchars($cenario) ?>">

            <button type="submit">
                Exportar para Excel
            </button>

        </form>

    </div>
    <div class="resultado-container">

        <h1>Resultado da Simulação</h1>
        <p style="text-align:center; color:#666;">Cenário: <strong><?= ucfirst($cenario) ?></strong></p>

        <div class="cards">

            <div class="card">
                <h3>Economia Anual</h3>
                <div class="valor">R$ <?= number_format($economia, 2, ",", ".") ?></div>
            </div>

            <div class="card">
                <h3>Payback</h3>
                <div class="valor"><?= round($payback, 2) ?> anos</div>
            </div>

            <div class="card">
                <h3>ROI</h3>
                <div class="valor"><?= number_format($roi, 2, ",", ".") ?>%</div>
            </div>

            <div class="card">
                <h3>CO₂ evitado</h3>
                <div class="valor"><?= number_format($co2, 2, ",", ".") ?> t</div>
            </div>

            <div class="card">
                <h3>TCO ICE</h3>
                <div class="valor">R$ <?= number_format($tcoICE, 2, ",", ".") ?></div>
            </div>

            <div class="card">
                <h3>TCO EV</h3>
                <div class="valor">R$ <?= number_format($tcoEV, 2, ",", ".") ?></div>
            </div>

            <div class="card">
                <h3>ESG</h3>
                <div class="valor"><?= $esg ?></div>
            </div>

            <div class="card">
                <h3>Viabilidade</h3>
                <div class="valor"><?= $viabilidade ?></div>
            </div>
            <div class="card">
                <h3>Investimento Infraestrutura</h3>
                <div class="valor">R$ <?= number_format($investInfra, 2, ",", ".") ?></div>
            </div>

            <div class="card">
                <h3>Demanda Energética Mensal</h3>
                <div class="valor"><?= number_format($demandaEnergia, 2, ",", ".") ?> kWh</div>
            </div>

            <div class="card">
                <h3>Custo Energia Mensal</h3>
                <div class="valor">R$ <?= number_format($custoEnergiaMes, 2, ",", ".") ?></div>
            </div>
            <div class="card">

                <h3>Capacidade Rede</h3>

                <div class="valor">

                    <?= $capacidadeStatus ?>

                </div>

            </div>

        </div>
        <?php
        // Normaliza para barras proporcionais
        $maxTCO = max($tcoICE, $tcoEV);
        $pctICE = $maxTCO > 0 ? round(($tcoICE / $maxTCO) * 100) : 0;
        $pctEV = $maxTCO > 0 ? round(($tcoEV / $maxTCO) * 100) : 0;
        $pctCO2 = min(100, round($co2 / 10 * 100)); // escala: 10t = 100%
        $pctROI = min(100, max(0, round($roi)));     // cap em 100% para visual
        ?>
        <div class="cards">

            <div class="card">

                <h3>Conservador</h3>

                <div class="valor">
                    R$ <?= number_format(
                        $economiaConservador,
                        2,
                        ",",
                        "."
                    ) ?>
                </div>

            </div>

            <div class="card">

                <h3>Moderado</h3>

                <div class="valor">
                    R$ <?= number_format(
                        $economiaModerado,
                        2,
                        ",",
                        "."
                    ) ?>
                </div>

            </div>

            <div class="card">

                <h3>Agressivo</h3>

                <div class="valor">
                    R$ <?= number_format(
                        $economiaAgressivo,
                        2,
                        ",",
                        "."
                    ) ?>
                </div>

            </div>

        </div>
        <div class="graficos">

            <div class="grafico-box">
                <h3>TCO ICE x EV (5 anos)</h3>
                <div class="barra-label">ICE — R$ <?= number_format($tcoICE, 0, ",", ".") ?></div>
                <div class="barra-fundo">
                    <div class="barra barra-ice" style="width:<?= $pctICE ?>%"></div>
                </div>
                <div class="barra-label">EV — R$ <?= number_format($tcoEV, 0, ",", ".") ?></div>
                <div class="barra-fundo">
                    <div class="barra barra-ev" style="width:<?= $pctEV ?>%"></div>
                </div>
            </div>

            <div class="grafico-box">
                <h3>CO₂ Evitado</h3>
                <div class="barra-label"><?= number_format($co2, 2, ",", ".") ?> toneladas</div>
                <div class="barra-fundo">
                    <div class="barra barra-co2" style="width:<?= $pctCO2 ?>%"></div>
                </div>
            </div>

            <div class="grafico-box">
                <h3>ROI</h3>
                <div class="roi-numero"><?= number_format($roi, 1, ",", ".") ?>%</div>
                <div class="barra-fundo">
                    <div class="barra barra-roi" style="width:<?= $pctROI ?>%"></div>
                </div>
                <div class="roi-label">Retorno sobre investimento</div>
            </div>

        </div>
        <div style="text-align:center; margin-top:30px;">
            <a href="index.html">Nova Simulação</a>
        </div>

    </div>

</body>

</html>