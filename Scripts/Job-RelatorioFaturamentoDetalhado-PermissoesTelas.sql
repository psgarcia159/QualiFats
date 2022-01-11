-- USE [admfin_qualidados_prod]
-- GO

--  Inclusão de rotina
insert	into [dbo].[Rotinas] ([roti_tx_Programa],[roti_tx_Ordem],[roti_tx_Classificacao],[roti_tx_Descricao],[roti_tx_Modulo]) 
	    values ('FrmGridRelatorio',1,'Movimentação','Visualizar Saldos','QualiFats');
insert	into [dbo].[Rotinas] ([roti_tx_Programa],[roti_tx_Ordem],[roti_tx_Classificacao],[roti_tx_Descricao],[roti_tx_Modulo]) 
		values ('FrmRelFaturamentoNew',1,'Movimentação','Visualizar Saldos','QualiFats');

--  Inclusão da permissão
insert	into [dbo].[Habilitacoes] (func_cd_Operador,roti_tx_Programa,roti_tx_Ordem,habi_bl_Habilitado) 
		values (15,'FrmGridRelatorio',1,'S');
insert into [dbo].[Habilitacoes] (func_cd_Operador,roti_tx_Programa,roti_tx_Ordem,habi_bl_Habilitado) 
		values (15,'FrmRelFaturamentoNew',1,'S');
