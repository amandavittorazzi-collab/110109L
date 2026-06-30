create or replace procedure integracaoestgem(ParPerIni              In Date
                                            ,ParPerFim              In Date
                                            ,ParTransfer            In VarChar2
                                            ,ParGemsInventario      In Integer
                                            ,ParIntegracaoTerceiros In Integer
                                            ,ParEmpresa             In VarChar2) is
   TYPE tVETOR IS VARRAY(7) OF VarChar2(1);
   vFaseTipo        tVETOR;
   vEmpresa         WorkEmp.Empresa%Type;
   vFaseFim         Numeric(1);
   vFase            Numeric(1);
   bPrimeiraPassada Boolean;
   vIcmsSt          EstGems.IcmsSt%Type;
   vDespAces        EstGems.DespAces%Type;
   vSegFrete        EstGems.SegFrete%Type;
   vPerSt           Numeric(16, 2);
   vPerDAces        Numeric(16, 2);
   vPerSFrete       Numeric(16, 2);
   vTotalST         Numeric(16, 2);
   vTotalBase       Numeric(16, 2);
   vBonificacao     CadTipoMovimento.Bonificacao%Type;
   vTipo            VarChar2(25);
   vData            EstGems.Data%Type;
   vRegistroGems    EstGems.Registro%Type;
   vTipoGems        EstGems.TipoGems%Type;
   vProduto         EstGemsItem.Produto%Type;
   vQuantidade      EstGemsItem.Quantidade%Type;
   vUnitario        EstGemsItem.Total%Type;
   vTotal           EstGemsItem.Total%Type;
   vValorIpi        EstGemsItem.Ipi%Type;
   vValorIcms       EstGemsItem.ValorIcms%Type;
   vBaseSt          EstGemsItem.BaseSt%Type;
   vValorIcmsSt     EstGemsItem.ValorIcmsSt%Type;
   VValorStNaoDestacado   EstGemsItem.ValorStNaoDestacado%Type;
   vValorDespAces   EstGemsItem.DespAces%Type;
   vValorSegFrete   EstGemsItem.SegFrete%Type;
   vValorPis        EstGemsItem.Pis%Type;
   vValorCofins     EstGemsItem.Cofins%Type;
   vValorCustoTotal Numeric(16, 2);
   vValorCusto      Numeric(16, 2);
   vSqlCount        Numeric(16);
   vPlaProduto      CadProdutoPlanilhaItem.Codigo%Type;
   vPlaQuantidade   CadProdutoPlanilhaItem.Quantidade%Type;
   vPlaPerc         CadProdutoPlanilhaItem.Total%Type;
   vPlaTotal        CadProdutoPlanilhaItem.Custototal%Type;
   vPlaUnitario     Numeric(16, 2);
/*   vTeste           varchar2(5);*/
begin
   Begin
      --SELECT Coalesce(Empresa, '00') Into vEmpresa From WorkEmp;
      vEmpresa := ParEmpresa;
   Exception
      When No_Data_Found Then
         vEmpresa := '00';
   End;
   vFaseTipo := tVETOR('1', '2', '3', '4', '7', '6', '5');
 
 
 
   Update EstGems
      Set EstoqueFiscalOk = Null
    Where Empresa = vEmpresa
      AND Data Between ParPerIni AND ParPerFim;
   If (ParTransfer = Upper('LivEstLote_EfetivaGemsInventario')) Or
      (ParGemsInventario = 1) Then
      Update EstGems
         Set EstoqueFiscalOk = 'X'
       Where Empresa = vEmpresa
         AND Data Between ParPerIni AND ParPerFim
         AND TipoGems <> '5';
   End If;
   If (ParIntegracaoTerceiros = 0) Then
      vFaseFim := 6;
   Else
      vFaseFim := 7;
   End If;
   For TblConsDat In (SELECT Data
                        From EstGems
                       Where EstoqueFiscalOk IS NULL
                         AND Empresa = vEmpresa
                         AND Data Between ParPerIni AND ParPerFim
                       Group By Data
                       Order By Data)
   Loop
      vFase            := 1;
      bPrimeiraPassada := False;
      While vFase <= vFaseFim
      Loop
         For TblConsGems In (SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 1
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueEntrada IS NOT NULL) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 2
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueEntrada Is Not Null
                                         Or EstoqueSaida Is Not Null) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 3
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueEntradaDV Is Not Null) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                               AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 4
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueSaidaDV Is Not Null) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 5
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueSaida Is Not Null) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 6
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueSaida Is Not Null) /*AND REGISTRO = '06004022'*/
                             UNION
                             SELECT Registro
                                   ,Data
                                   ,TipoGems
                                   ,Empresa
                                   ,nvl(EmpresaEntrada,Empresa) as EmpresaEntrada
                                   ,TipoMovimento
                                   ,IcmsSt
                                   ,DespAces
                                   ,SegFrete
                               From EstGems
                              Where TipoGems = vFaseTipo(vFase)
                                AND Empresa = vEmpresa
                                AND Data = TblConsDat.Data
                                AND ConferidoOk = 'X'
                                AND EstoqueFiscalOk Is Null
                                AND vFase = 7
                                AND TipoMovimento In
                                    (SELECT Codigo
                                       From CadTipoMovimento
                                      Where EstoqueEntrada Is Not Null
                                         OR EstoqueSaida Is Not Null
                                         OR EstoqueEntradaDV Is Not Null
                                         OR EstoqueSaidaDV Is Not Null) /*AND REGISTRO = '06004022'*/)
         Loop
            If (Not bPrimeiraPassada) Then
               bPrimeiraPassada := True;
               vIcmsSt          := Nvl(TblConsGems.IcmsSt, 0);
               vDespAces        := Nvl(TblConsGems.DespAces, 0);
               vSegFrete        := Nvl(TblConsGems.SegFrete, 0);
               vPerSt           := 0;
               vPerDAces        := 0;
               vPerSFrete       := 0;
               If (vIcmsSt > 0) Then
                  Begin
                     SELECT Sum(I.Total) As TotalST
                       Into vTotalST
                       From EstGemsItem I
                           ,CadProduto  P
                      Where I.Produto = P.Codigo
                        AND I.Registro = TblConsGems.Registro
                        AND P.Situacao In ('010'
                                          ,'030'
                                          ,'060'
                                          ,'070'
                                          ,'110'
                                          ,'130'
                                          ,'170'
                                          ,'210'
                                          ,'230'
                                          ,'260'
                                          ,'270');
                  Exception
                     When No_Data_Found Then
                        vTotalST := 0;
                  End;
                  vPerSt := vIcmsSt / vTotalST * 100;
               End If;
               If ((vDespAces > 0) Or (vSegFrete > 0)) Then
                  Begin
                     SELECT Sum(Total) As TotalBase
                       Into vTotalBase
                       From EstGemsItem
                      Where Registro = TblConsGems.Registro;
                  Exception
                     When No_Data_Found Then
                        vTotalBase := 0;
                  End;
               End If;
               If (vDespAces > 0) Then
                  vPerDAces := vDespAces / vTotalBase * 100;
               End If;
               If (vSegFrete > 0) Then
                  vPerSFrete := vSegFrete / vTotalBase * 100;
               End If;
            End If;
            Begin
               SELECT Bonificacao
                 Into vBonificacao
                 From CadTipoMovimento
                Where Codigo = TblConsGems.TipoMovimento;
            Exception
               When No_Data_Found Then
                  vBonificacao := '';
            End;
            If (TblConsGems.TipoGems = '1') Then
               vTipo := 'COMPRAS';
            End If;
            If ((TblConsGems.TipoGems = '1') AND (vBonificacao = 'X')) Then
               vTipo := 'ENTR.BONIF';
            End If;
            If ((TblConsGems.TipoGems = '2') AND
               (TblConsGems.EmpresaEntrada = TblConsGems.Empresa)) Then
               vTipo := 'TR.ENTRADA';
            End If;
            If ((TblConsGems.TipoGems = '2') AND
               (TblConsGems.EmpresaEntrada <> TblConsGems.Empresa)) Then
               vTipo := 'TR.SAIDA';
            End If;
            If (TblConsGems.TipoGems = '3') Then
               vTipo := 'ENTR.DVS';
            End If;
            If (TblConsGems.TipoGems = '4') Then
               vTipo := 'SAIDA.DVS';
            End If;
            If (TblConsGems.TipoGems = '5') Then
               vTipo := 'INVENTARIO';
            End If;
            If (TblConsGems.TipoGems = '6') Then
               vTipo := 'DEVOLUÇÃO';
            End If;
            If (TblConsGems.TipoGems = '7' AND TblConsGems.TipoMovimento = '001' ) Then
               vTipo := 'SAIDA.FAT';
            End If;
            If (TblConsGems.TipoGems = '7' AND TblConsGems.TipoMovimento <> '001' ) Then
               vTipo := 'SAIDA.DIR';
            End If;
            For TblConsGemsItem In (SELECT I.Produto AS Produto
                                          ,I.Quantidade * I.Embalagem AS Quantidade
                                          ,I.Unitario AS Unitario
                                          ,I.Total AS Total
                                          ,ROUND(Nvl(I.Ipi,0), 2) AS ValorIpi
                                          ,ROUND(Nvl(I.ValorIcms,0), 2) AS ValorIcms
                                          ,CASE
                                              WHEN (P.Situacao IN
                                                   ( '010'
                                                    ,'030'
                                                    ,'060'
                                                    ,'070'
                                                    ,'110'
                                                    ,'130'
                                                    ,'170'
                                                    ,'210'
                                                    ,'230'
                                                    ,'260'
                                                    ,'270')) THEN
                                               I.Total
                                              ELSE
                                               0
                                           END AS BaseSt
                                          ,CASE
                                              WHEN (P.Situacao IN
                                                   ( '010'
                                                    ,'030'
                                                    ,'060'
                                                    ,'070'
                                                    ,'110'
                                                    ,'130'
                                                    ,'170'
                                                    ,'210'
                                                    ,'230'
                                                    ,'260'
                                                    ,'270')) THEN
                                               I.Total * Nvl(vPerSt,0) / 100
                                              ELSE
                                               0
                                           END AS ValorIcmsSt
                                          ,ROUND(Nvl(I.ValorStNaoDestacado,0), 2)  AS ValorStNaoDestacado
                                          ,ROUND(Nvl(I.DespAces,0), 2)  AS ValorDespAces
                                          ,ROUND(Nvl(I.SegFrete,0), 2)  AS ValorSegFrete
                                          ,ROUND(Nvl(I.Pis,0), 2)  AS ValorPis
                                          ,ROUND(Nvl(I.Cofins,0), 2)  AS ValorCofins
                                      FROM EstGemsItem I
                                          ,CadProduto  P
                                     WHERE I.Produto = P.Codigo
                                       AND I.Registro = TblConsGems.Registro
                                       AND vIcmsSt > 0 /*AND PRODUTO = '08077-5'*/
                                    UNION
                                    SELECT I.Produto AS Produto
                                          ,I.Quantidade * I.Embalagem AS Quantidade
                                          ,I.Unitario AS Unitario
                                          ,I.Total AS Total
                                          ,ROUND(Nvl(I.Ipi,0), 2) AS ValorIpi
                                          ,ROUND(Nvl(I.ValorIcms,0), 2) AS ValorIcms
                                          ,0 AS BaseSt
                                          ,0 AS ValorIcmsSt
                                          ,ROUND(Nvl(I.ValorStNaoDestacado,0), 2)  AS ValorStNaoDestacado
                                          ,ROUND(Nvl(I.DespAces,0), 2) AS ValorDespAces
                                          ,ROUND(Nvl(I.SegFrete,0), 2) AS ValorSegFrete
                                          ,ROUND(Nvl(I.Pis,0), 2) AS ValorPis
                                          ,ROUND(Nvl(I.Cofins,0), 2) AS ValorCofins
                                      FROM EstGemsItem I
                                     WHERE I.Registro = TblConsGems.Registro
                                       AND vIcmsSt = 0 /*AND PRODUTO = '08077-5'*/)
            Loop
               vData         := TblConsGems.Data;
               vRegistroGems := TblConsGems.Registro;
               vTipoGems     := TblConsGems.TipoGems;
               vProduto      := TblConsGemsItem.Produto;
               vQuantidade   := TblConsGemsItem.Quantidade;
               If (vQuantidade <> 0) Then
                  vUnitario := TblConsGemsItem.Total / vQuantidade;
               Else
                  vUnitario := 0;
               End If;
 
               vTotal           := TblConsGemsItem.Total;
               vValorIpi        := TblConsGemsItem.ValorIpi;
               vValorIcms       := TblConsGemsItem.ValorIcms;
               vBaseSt          := TblConsGemsItem.BaseSt;
               vValorIcmsSt     := TblConsGemsItem.ValorIcmsSt;
               VValorStNaoDestacado:= TblConsGemsItem.ValorStNaoDestacado;
               vValorDespAces   := TblConsGemsItem.ValorDespAces;
               vValorSegFrete   := TblConsGemsItem.ValorSegFrete;
               vValorPis        := TblConsGemsItem.ValorPis;
               vValorCofins     := TblConsGemsItem.ValorCofins;
               if( vValorDespAces is null) then
                   vValorDespAces := 0;
               end if;
               vValorCustoTotal := vTotal + vValorIpi - vValorIcms +/* vValorIcmsSt +*/ VValorStNaoDestacado + vValorDespAces + vValorSegFrete - vValorPis - vValorCofins ;
               If (vQuantidade > 0) Then
                  vValorCusto := vValorCustoTotal / vQuantidade;
               Else
                  vValorCusto := 0;
               End If;
               If (TblConsGems.TipoGems = '7') Then
                  Begin
                     SELECT Count(Produto) As CountProduto
                       Into vSqlCount
                       From CadProdutoPlanilha
                      Where Produto = vProduto;
                  Exception
                     When No_Data_Found Then
                        vSqlCount := 0;
                  End;
                  If (vSqlCount > 0) Then
                     Begin
                        SELECT Sum(Total) As Total
                          Into vTotal
                          From CadProdutoPlanilhaItem
                         Where Produto = vProduto;
                     Exception
                        When No_Data_Found Then
                           vTotal := 0;
                     End;
                     For TblConsPlaItem In (SELECT Codigo
                                                  ,Quantidade
                                                  ,Total
                                              From CadProdutoPlanilhaItem
                                             Where Produto = vProduto
                                             Order By Codigo)
                     Loop
                        vPlaProduto    := TblConsPlaItem.Codigo;
                        vPlaQuantidade := TblConsPlaItem.Quantidade;
                        If (vTotal <> 0) Then
                           vPlaPerc     := TblConsPlaItem.Total / vTotal;
                           vPlaTotal    := vValorCustoTotal * vPlaPerc;
                           vPlaUnitario := vPlaTotal / vPlaQuantidade;
                        Else
                           vPlaPerc     := 0;
                           vPlaTotal    := 0;
                           vPlaUnitario := 0;
                        End If;
                        Insert Into LivEstMovimento NoLogging
                           (Registro
                           ,Data
                           ,Gems
                           ,Empresa
                           ,Tipo
                           ,Produto
                           ,Inicial
                           ,InicialCM
                           ,InicialTotal
                           ,Quantidade
                           ,Unitario
                           ,Ipi
                           ,Icms
                           ,PisCofins
                           ,SegFrete
                           ,Custo
                           ,CustoTotal
                           ,Final
                           ,FinalCM
                           ,FinalTotal
                           ,CustoOk)
                        Values
                           (LivEstMovimento_Seq.NextVal --Registro
                           ,vData --Data
                           ,vRegistroGems --Gems
                           ,vEmpresa --Empresa
                           ,vTipo --Tipo
                           ,vPlaProduto --Produto
                           ,0 --Inicial
                           ,0 --InicialCM
                           ,0 --InicialTotal
                           ,vPlaQuantidade --Quantidade
                           ,vPlaUnitario --Unitario
                           ,vValorIpi * vPlaPerc --Ipi
                           ,vValorIcms + vValorIcmsSt + VValorStNaoDestacado--Icms
                           ,(vValorPis + vValorCofins) * vPlaPerc --PisCofins
                           ,vValorDespAces + vValorSegFrete --SegFrete
                           ,vPlaUnitario --Custo
                           ,vPlaTotal --CustoTotal
                           ,0 --Final
                           ,0 --FinalCM
                           ,0 --FinalTotal
                           ,'N'); --CustoOk
                     End Loop;
                  Else
                     Insert Into LivEstMovimento NoLogging
                        (Registro
                        ,Data
                        ,Gems
                        ,Empresa
                        ,Tipo
                        ,Produto
                        ,Inicial
                        ,InicialCM
                        ,InicialTotal
                        ,Quantidade
                        ,Unitario
                        ,Ipi
                        ,Icms
                        ,PisCofins
                        ,SegFrete
                        ,Custo
                        ,CustoTotal
                        ,Final
                        ,FinalCM
                        ,FinalTotal
                        ,CustoOk)
                     Values
                        (LivEstMovimento_Seq.NextVal --Registro
                        ,vData --Data
                        ,vRegistroGems --Gems
                        ,vEmpresa --Empresa
                        ,vTipo --Tipo
                        ,vProduto --Produto
                        ,0 --Inicial
                        ,0 --InicialCM
                        ,0 --InicialTotal
                        ,vQuantidade --Quantidade
                        ,vUnitario --Unitario
                        ,vValorIpi --Ipi
                        ,vValorIcms + vValorIcmsSt + VValorStNaoDestacado --Icms
                        ,vValorPis + vValorCofins --PisCofins
                        ,vValorDespAces + vValorSegFrete --SegFrete
                        ,vValorCusto --Custo
                        ,vValorCustoTotal --CustoTotal
                        ,0 --Final
                        ,0 --FinalCM
                        ,0 --FinalTotal
                        ,'N'); --CustoOk
                  End If;
               Else
                  Insert Into LivEstMovimento NoLogging
                     (Registro
                     ,Data
                     ,Gems
                     ,Empresa
                     ,Tipo
                     ,Produto
                     ,Inicial
                     ,InicialCM
                     ,InicialTotal
                     ,Quantidade
                     ,Unitario
                     ,Ipi
                     ,Icms
                     ,PisCofins
                     ,SegFrete
                     ,Custo
                     ,CustoTotal
                     ,Final
                     ,FinalCM
                     ,FinalTotal
                     ,CustoOk)
                  Values
                     (LivEstMovimento_Seq.NextVal --Registro
                     ,vData --Data
                     ,vRegistroGems --Gems
                     ,vEmpresa --Empresa
                     ,vTipo --Tipo
                     ,vProduto --Produto
                     ,0 --Inicial
                     ,0 --InicialCM
                     ,0 --InicialTotal
                     ,vQuantidade --Quantidade
                     ,vUnitario --Unitario
                     ,vValorIpi --Ipi
                     ,vValorIcms + vValorIcmsSt + VValorStNaoDestacado--Icms
                     ,vValorPis + vValorCofins --PisCofins
                     ,vValorDespAces + vValorSegFrete --SegFrete
                     ,vValorCusto --Custo
                     ,vValorCustoTotal --CustoTotal
                     ,0 --Final
                     ,0 --FinalCM
                     ,0 --FinalTotal
                     ,'N'); --CustoOk
               End If;
            End Loop;
            Update EstGems
               Set EstoqueFiscalOK = 'X'
             Where Registro = vRegistroGems;
            --Commit;
         End Loop;
         vFase := vFase + 1;
      End Loop;
   End Loop;
End IntegracaoEstGem;
