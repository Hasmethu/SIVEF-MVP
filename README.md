# SIVEF — Sistema Inteligente de Viabilidade para Eletrificação de Frotas

SIVEF (Sistema Inteligente de Viabilidade para Eletrificação de Frotas) é um sistema desenvolvido como produto técnico de um projeto acadêmico voltado à análise de viabilidade para transição de frotas institucionais de veículos a combustão interna (ICE) para veículos elétricos (EV).

O objetivo da aplicação é apoiar gestores públicos e privados na tomada de decisão por meio de indicadores econômicos, operacionais, ambientais e de infraestrutura, utilizando uma arquitetura simples, de fácil manutenção e baixo acoplamento tecnológico.

O sistema foi projetado priorizando simplicidade, aplicabilidade prática e utilização de tecnologias amplamente acessíveis, evitando dependência de serviços externos, bancos de dados complexos ou ferramentas de inteligência artificial.

## Funcionalidades

* Cadastro operacional da frota
* Simulação econômica entre veículos ICE e EV
* Cálculo de TCO (Total Cost of Ownership)
* Análise de ROI (Retorno sobre Investimento)
* Cálculo de Payback
* Cálculo de custo operacional por quilômetro
* Estimativa de emissões evitadas de CO₂
* Indicadores ESG
* Simulação de cenários prospectivos
* Avaliação de infraestrutura de recarga
* Estimativa de demanda energética
* Verificação de adequação da capacidade elétrica
* Dashboard de indicadores estratégicos
* Exportação automática de resultados para Excel
* Geração de gráficos comparativos

## Tecnologias Utilizadas

* PHP
* HTML
* CSS
* Excel (.xlsx)
* PhpSpreadsheet

## Arquitetura do Projeto

A arquitetura foi construída para manter baixo nível de complexidade tecnológica.

O Excel atua como mecanismo principal de cálculo e consolidação de indicadores, enquanto o PHP é responsável pela integração entre interface, processamento de dados e apresentação dos resultados.

Não são utilizados:

* Banco de dados
* APIs externas
* Frameworks complexos
* Machine Learning
* Serviços externos
* Inteligência Artificial para processamento analítico

## Estrutura Atual

```text
index.html
processar.php
exportar.php
style.css
SIVEF_MVP.xlsx
composer.json
composer.lock
```

## Objetivo Técnico

O projeto busca aproximar um ambiente acadêmico de pesquisa aplicada de uma solução funcional de apoio à decisão para eletrificação de frotas, mantendo foco em simplicidade operacional, transparência metodológica e facilidade de implantação.

## Status

Em desenvolvimento contínuo.
MVP funcional em evolução incremental.
