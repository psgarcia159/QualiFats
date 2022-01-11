-- USE [admfin_qualidados_prod]
-- GO

/****** Object:  View [dbo].[ConsFATSFaturamentoDetalhado]    Script Date: 14/10/2021 14:46:42 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER VIEW [dbo].[ConsFATSFaturamentoDetalhado]
AS

	SELECT DISTINCT
		FornClientes.focl_tx_RazaoSocial,
		FornClientes.focl_tx_CgcCpf,
		NotasFiscais.nofi_nr_documento,
		NotasFiscais.nofi_tx_historico,
		NotasFiscais.nofi_tx_status,
		NotasFiscais.nofi_vl_valor,
		NotasFiscais.focl_cd_FornCli,
		NotasFiscais.nofi_nr_fatura,
		TipoDocumentos.tido_tx_Sigla,
		NotasFiscais.nofi_dt_entrada,
		month(NotasFiscais.nofi_dt_entrada)									AS Mes,
		convert(varchar, year(NotasFiscais.nofi_dt_entrada))				AS Ano,
		('01' + '/' + convert(varchar, month(NotasFiscais.nofi_dt_entrada))
			+ '/' + convert(varchar, year(NotasFiscais.nofi_dt_entrada))) 	AS MesAno,
		FornClientes.focl_tx_Classe,
		Empresas.empr_cd_Empresa,
		FornClientes.focl_tx_Estado,
		Distribuicao.iden_cd_Projeto,
		Duplicatas.dupl_dt_pagrec,
		Duplicatas.dupl_dt_vencimento,
		NotasFiscais.nofi_cd_notafiscal,
		NotasFiscais.nofi_dt_emissao,
		CentroResultados.cere_cd_Pcr,
		CentroResultados.cere_cd_Estruturado,
		CentroResultados.cere_tx_Descricao,
		Filiais.fili_cd_filial,
		Filiais.fili_tx_descricao,
		ContratosFATS.cofa_cd_Codigo,
		ContratosFATS.cofa_tx_Contrato,
		ContratosFATS.cofa_tx_Descricao,
		ContratosFATS.cofa_tx_tipoContrato,
		LeiComplementar.leco_tx_item										AS LeiISS,
		ContratosFATS.cofa_dt_baseReajuste,
		Duplicatas.dupl_tx_status											AS StatusDuplicata,
		Duplicatas.dupl_vl_valor											AS ValorDuplicata,
		BoletimMedicao.bome_cd_codigo,
		BoletimMedicao.bome_nr_numero,
		BoletimMedicao.bome_vl_total,
		BoletimMedicao.bome_dt_competencia,
		('01' + '/' + convert(varchar, month(BoletimMedicao.bome_dt_competencia))
		+ '/' + convert(varchar, year(BoletimMedicao.bome_dt_competencia)))	AS MesAnoMedicao,
		/*
		ISNULL(ContratosFATS.cofa_vl_ISS, 0)								AS PercentualISS,
		ISNULL(ContratosFATS.cofa_vl_INSS, 0)								AS PercentualINSS,
		ISNULL(ContratosFATS.cofa_vl_PIS, 0)								AS PercentualPIS,
		ISNULL(DescontoPIS.valor, 0)										AS ValorPIS,
		ISNULL(ContratosFATS.cofa_vl_COFINS, 0)								AS PercentualCOFINS,
		ISNULL(DescontoCOFINS.valor, 0)										AS ValorCOFINS,
		ISNULL(ContratosFATS.cofa_vl_CSLL, 0)								AS PercentualCSLL,
		ISNULL(DescontoCSLL.valor, 0)										AS ValorCSLL,
		ISNULL(ContratosFATS.cofa_vl_IRPJ, 0)								AS PercentualIRPJ,
		ISNULL(DescontoIRRF.valor, 0)										AS ValorIRRF,
		*/
		--
		-- Valores e percentuais apurados em DescontosNF (retenções)
		-----------------------------------------------------------------------------------------------
		--
		-- Calcula o percentual do ISS retido a partir do valor descontado apurado em DescontoISS
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoISS.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoISS.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercISSRetido,
		--
		-- Valor do ISS retido, a partir do valor descontado apurado em DescontoISS
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoISS.valor,0)											AS ValorISSRetido,
		--
		-- Calcula o percentual do INSS retido a partir do valor descontado apurado em DescontoINSS
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoINSS.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoINSS.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercINSSRetido,
		--
		-- Valor do INSS retido a partir do valor descontado apurado em DescontoINSS
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoINSS.valor,0)										AS ValorINSSRetido,
		--
		-- Calcula o percentual do PIS retido a partir do valor descontado apurado em DescontoPIS
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoPIS.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoPIS.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercPISRetido,
		--
		-- Valor do PIS retido a partir do valor descontado apurado em DescontoPIS
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoPIS.valor,0)											AS ValorPISRetido,
		--
		-- Calcula o percentual do COFINS retido a partir do valor descontado apurado em DescontoCOFINS
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoCOFINS.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoCOFINS.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercCOFINSRetido,
		--
		-- Valor do COFINS retido a partir do valor descontado apurado em DescontoCOFINS
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoCOFINS.valor,0)										AS ValorCOFINSRetido,
		--
		-- Calcula o percentual do CSLL retido a partir do valor descontado apurado em DescontoCSLL
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoCSLL.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoCSLL.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercCSLLRetido,
		--
		-- Valor do CSLL retido a partir do valor descontado apurado em DescontoCSLL
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoCSLL.valor,0)										AS ValorCSLLRetido,
		--
		-- Calcula o percentual do IRRF retido a partir do valor descontado apurado em DescontoIRRF
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoIRRF.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoIRRF.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercIRRFRetido,
		--
		-- Valor do IRRF retido a partir do valor descontado apurado em DescontoIRRF
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoIRRF.valor,0)										AS ValorIRRFRetido,
		--
		-- Calcula o percentual de Outras retenções a partir do valor descontado apurado em DescontoOutros
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN DescontoOutros.valor > 0 THEN
				CONVERT(DECIMAL(18,2),(DescontoOutros.valor/NotasFiscais.nofi_vl_valor)* 100)
			ELSE
				0
		END																	AS PercOUTROSRetido,
		--
		-- Valor de Outras retenções a partir do valor descontado apurado em DescontoOutros
		-----------------------------------------------------------------------------------------------
		ISNULL(DescontoOutros.valor,0)										AS ValorOUTROSRetido,
		--
		-- Soma dos valores descontados/Retidos na NF, total das retenções da nota
		-----------------------------------------------------------------------------------------------
		(SELECT SUM(deen_vl_valor)
		 FROM DescontosNF
		 WHERE NotasFiscais.nofi_nr_fatura = DescontosNF.deen_nr_fatura)	AS deen_vl_valor,
		--
		-- Valores e percentuais apurados em dados do Contrato (provisionamento do valor devido)
		-----------------------------------------------------------------------------------------
		--
		-- Percentual de ISS devido/provisionado e nome da cidade (Tabela Identificadores)
		-----------------------------------------------------------------------------------------------
		ISNULL(Identificadores.iden_vl_valor,0)								AS PercISSDevido,
		Identificadores.iden_tx_descricao,
		--
		-- Calcula o valor do ISS devido/provisionado a partir da tabela Identificadores
		-- (não utiliza o percentual estabelecido no contrato)
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN iden_vl_valor > 0 THEN
				(iden_vl_valor/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorISSDevido,
		--
		-- Percentual INSS devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_INSS, 0)								AS PercINSSDevido,
		--
		-- Calcula o valor do INSS devido/provisionado, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_INSS > 0 THEN
				(ContratosFATS.cofa_vl_INSS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorINSSDevido,
		--
		-- Percentual PIS devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_PIS, 0)								AS PercPISDevido,
		--
		-- Calcula o valor do PIS devido/provisionado, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_PIS > 0 THEN
				(ContratosFATS.cofa_vl_PIS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorPISDevido,
		--
		-- Percentual COFINS devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_COFINS, 0)								AS PercCOFINSDevido,
		--
		-- Calcula o valor do COFINS devido/provisionado, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_COFINS > 0 THEN
				(ContratosFATS.cofa_vl_COFINS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorCOFINSDevido,
		--
		-- Percentual CSLL devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_CSLL, 0)								AS PercCSLLDevido,
		--
		-- Calcula o valor do CSLL devido/provisionado, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_CSLL > 0 THEN
				(ContratosFATS.cofa_vl_CSLL/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorCSLLDevido,
		--
		-- Percentual IRRF devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_IRPJ, 0)								AS PercIRRFDevido,
		--
		-- Calcula o valor do IRRF devido/provisionado, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_IRPJ > 0 THEN
				(ContratosFATS.cofa_vl_IRPJ/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorIRRFDevido,
		--
		-- Percentual Garantia de Contrato devido/provisionado, conforme contrato
		-----------------------------------------------------------------------------------------------
		ISNULL(ContratosFATS.cofa_vl_GarantiaContrato, 0)					AS PercGARANTIADevido,
		--
		-- Calcula o valor da Garantia devida/provisionada, conforme definido em contrato
		-----------------------------------------------------------------------------------------------
		CASE
			WHEN ContratosFATS.cofa_vl_GarantiaContrato > 0 THEN
				(ContratosFATS.cofa_vl_GarantiaContrato/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	AS ValorGARANTIADevido,
		--
		-- Valor Total de retenções e impostos
		-----------------------------------------------------------------------------------------------
		(ISNULL(DescontoISS.valor,0) 	+
		 ISNULL(DescontoINSS.valor,0) 	+
		 ISNULL(DescontoPIS.valor,0) 	+
		 ISNULL(DescontoCOFINS.valor,0) +
		 ISNULL(DescontoCSLL.valor,0) 	+
		 ISNULL(DescontoIRRF.valor,0)) 										As TotalValoresRetidos,
		--
		-- Valor Liquido, é igual ao valor da nota menos o total de retenções e impostos, menos
		-- a garantia contratual
		-----------------------------------------------------------------------------------------------
		NotasFiscais.nofi_vl_valor 		-
		(ISNULL(DescontoISS.valor,0) 	+
		 ISNULL(DescontoINSS.valor,0) 	+
		 ISNULL(DescontoPIS.valor,0) 	+
		 ISNULL(DescontoCOFINS.valor,0) +
		 ISNULL(DescontoCSLL.valor,0) 	+
		 ISNULL(DescontoIRRF.valor,0))  -
		(CASE
			WHEN ContratosFATS.cofa_vl_GarantiaContrato > 0 THEN
				(ContratosFATS.cofa_vl_GarantiaContrato/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END)																As ValorLiquido,
		--
		-- Receita Liquida, é igual ao valor da nota menos valores devidos/provisionados, menos
		-- a garantia contratual
		-----------------------------------------------------------------------------------------------
		NotasFiscais.nofi_vl_valor 		-
		-- ValorISSDevido
		(CASE
			WHEN iden_vl_valor > 0 THEN
				(iden_vl_valor/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END								+
		-- ValorINSSDevido
		CASE
			WHEN ContratosFATS.cofa_vl_INSS > 0 THEN
				(ContratosFATS.cofa_vl_INSS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END								+
		-- ValorPISDevido
		CASE
			WHEN ContratosFATS.cofa_vl_PIS > 0 THEN
				(ContratosFATS.cofa_vl_PIS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END								+
		-- ValorCOFINSDevido
		CASE
			WHEN ContratosFATS.cofa_vl_COFINS > 0 THEN
				(ContratosFATS.cofa_vl_COFINS/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END								+
		-- ValorCSLLDevido
		CASE
			WHEN ContratosFATS.cofa_vl_CSLL > 0 THEN
				(ContratosFATS.cofa_vl_CSLL/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END								+
		-- ValorIRRFDevido
		CASE
			WHEN ContratosFATS.cofa_vl_IRPJ > 0 THEN
				(ContratosFATS.cofa_vl_IRPJ/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END) 							-
		-- ValorGARANTIADevido
		CASE
			WHEN ContratosFATS.cofa_vl_GarantiaContrato > 0 THEN
				(ContratosFATS.cofa_vl_GarantiaContrato/100) * NotasFiscais.nofi_vl_valor
			ELSE
				0
		END																	As ReceitaLiquida
		--
		FROM NotasFiscais
		INNER JOIN 		Empresas 			ON NotasFiscais.empr_cd_empresa 	= Empresas.empr_cd_Empresa
		INNER JOIN 		Duplicatas 			ON Duplicatas.dupl_nr_fatura 		= NotasFiscais.nofi_nr_fatura
		INNER JOIN 		TipoDocumentos 		ON NotasFiscais.tido_cd_TipoDoc 	= TipoDocumentos.tido_cd_TipoDoc
		LEFT OUTER JOIN FornClientes 		ON NotasFiscais.focl_cd_FornCli 	= FornClientes.focl_cd_FornCli
		INNER JOIN 		Distribuicao 		ON Distribuicao.nofi_cd_notafiscal 	= NotasFiscais.nofi_cd_notafiscal
		LEFT JOIN 		CentroResultados 	ON CentroResultados.cere_cd_Pcr 	= Distribuicao.cere_cd_Pcr
		LEFT JOIN 		Identificadores 	ON Identificadores.iden_cd_Projeto 	= Distribuicao.iden_cd_Projeto
		LEFT JOIN 		Filiais 			ON Filiais.fili_cd_filial 			= CentroResultados.fili_cd_filial
		LEFT JOIN 		ContratosFATS 		ON ContratosFATS.cofa_cd_Codigo 	= NotasFiscais.cofa_cd_codigo
		LEFT JOIN 		BoletimMedicao 		ON BoletimMedicao.cofa_cd_Codigo 	= NotasFiscais.cofa_cd_codigo  AND  EOMONTH(BoletimMedicao.bome_dt_competencia) = EOMONTH(NotasFiscais.nofi_dt_emissao)
		LEFT JOIN 		LeiComplementar     ON LeiComplementar.leco_cd_codigo 	= ContratosFATS.leco_cd_codigo
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'ISS' OR DescontosImpostos.desc_tx_descricao LIKE '%ISS%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoISS ON DescontoISS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'INSS' OR DescontosImpostos.desc_tx_descricao LIKE '%INSS%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoINSS ON DescontoINSS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'PIS' OR DescontosImpostos.desc_tx_descricao LIKE '%PIS%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoPIS ON DescontoPIS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'COFI' OR DescontosImpostos.desc_tx_descricao LIKE '%COFINS%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoCOFINS ON DescontoCOFINS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'CSLL' OR DescontosImpostos.desc_tx_descricao LIKE '%CONTRIBUIÇÃO SOCIAL%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoCSLL ON DescontoCSLL.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE (DescontosImpostos.desc_tx_tipo = 'IRRF' OR DescontosImpostos.desc_tx_descricao LIKE '%IRRF%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoIRRF ON DescontoIRRF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
		LEFT JOIN
		(
			SELECT
				DescontosNF.deen_nr_fatura,
				SUM(deen_vl_valor) valor
			FROM DescontosNF
			INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
			WHERE DescontosImpostos.desc_tx_tipo 		NOT IN 	('ISS', 'INSS', 'PIS', 'COFI', 'CSLL', 'IRRF')
			OR (DescontosImpostos.desc_tx_descricao 	NOT LIKE '%ISS%'
			AND  DescontosImpostos.desc_tx_descricao 	NOT LIKE '%INSS%'
			AND  DescontosImpostos.desc_tx_descricao 	NOT LIKE '%PIS%'
			AND  DescontosImpostos.desc_tx_descricao 	NOT LIKE '%COFINS%'
			AND  DescontosImpostos.desc_tx_descricao 	NOT LIKE '%CONTRIBUIÇÃO SOCIAL%'
			AND  DescontosImpostos.desc_tx_descricao 	NOT LIKE '%IRRF%')
			GROUP BY DescontosNF.deen_nr_fatura
		) DescontoOutros ON DescontoOutros.deen_nr_fatura = NotasFiscais.nofi_nr_fatura

	WHERE (NotasFiscais.nofi_tx_TipoMov = 'E')

GO

