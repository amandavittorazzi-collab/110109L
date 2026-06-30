create or replace procedure VerEstoque(ParEmpresa    In String
                                      ,ParProduto    In String
                                      ,ParData       In String
                                      ,Inicial_Final In String
                                      ,pEstoqueQtd   Out Number
                                      ,pEstoqueUni   Out Number
                                      ,pEstoqueVlr   Out Number) is
   EstoqueData    VarChar2(10);
   EstoqueDataIni VarChar2(10);
   EstoqueDataFin VarChar2(10);
   EstoqueIniQtd  Numeric(17, 3);
   EstoqueIniUni  Numeric(17, 3);
   EstoqueIniVlr  Numeric(17, 3);
   vData          Date;
   vFinal         Numeric(17, 3);
   vFinalCM       Numeric(17, 3);
   vFinalTotal    Numeric(17, 3);
   EstoqueFimQtd  Numeric(17, 3);
   EstoqueFimUni  Numeric(17, 3);
   EstoqueFimVlr  Numeric(17, 3);
begin
   if (Inicial_Final = 'I') then
      EstoqueData    := '00/00/0000';
      EstoqueDataIni := '00/00/0000';
      EstoqueIniQtd  := 0;
      EstoqueIniUni  := 0;
      EstoqueIniVlr  := 0;
      For R1 In (SELECT Data
                       ,Inicial
                       ,InicialCM
                       ,InicialTotal
                       ,Final
                       ,FinalCM
                       ,FinalTotal
                   FROM (SELECT *
                           FROM (SELECT LivEstMovimento.Data         AS Data
                                       ,EstMovimentoTipo.Codigo      AS Codigo
                                       ,LivEstMovimento.Registro     AS Registro
                                       ,LivEstMovimento.Gems         AS Gems
                                       ,LivEstMovimento.Inicial      AS Inicial
                                       ,LivEstMovimento.InicialCM    AS InicialCM
                                       ,LivEstMovimento.InicialTotal AS InicialTotal
                                       ,LivEstMovimento.Final        AS Final
                                       ,LivEstMovimento.FinalCM      AS FinalCM
                                       ,LivEstMovimento.FinalTotal   AS FinalTotal
                                   FROM LivEstMovimento
                                       ,EstMovimentoTipo
                                  WHERE LivEstMovimento.Tipo =
                                        EstMovimentoTipo.Tipo
                                    AND LivEstMovimento.Produto = ParProduto
                                    AND LivEstMovimento.Empresa = ParEmpresa
                                    AND LivEstMovimento.Data IN
                                        (SELECT MAX(Data)
                                           FROM LivEstMovimento
                                          WHERE Data <
                                                to_date(ParData, 'dd/mm/yyyy')
                                            AND Produto = ParProduto
                                            AND Empresa = ParEmpresa))
                          ORDER BY Data     DESC
                                  ,Codigo   DESC
                                  ,Registro DESC
                                  ,Gems     DESC)
                  WHERE ROWNUM = 1)
      Loop
         EstoqueData    := to_char(R1.Data, 'DD/MM/YYYY');
         EstoqueDataIni := to_char(R1.Data, 'DD/MM/YYYY');
         If (R1.Data > Trunc(Sysdate)) Then
            EstoqueIniQtd := R1.Inicial;
            EstoqueIniUni := R1.InicialCM;
            EstoqueIniVlr := R1.InicialTotal;
         Else
            Begin
               select finalcm
                 into vFinalCM
                 from (SELECT Coalesce(livestmovimento.finalcm, 0) as finalcm
                         FROM LivEstMovimento
                             ,EstMovimentoTipo
                        WHERE LivEstMovimento.Tipo = EstMovimentoTipo.Tipo
                          AND TO_CHAR(Livestmovimento.Data, 'RRRRMMDD') ||
                              LivestMovimento.Registro in
                              (SELECT MAX(TO_CHAR(Data, 'RRRRMMDD') ||
                                          Registro)
                                 FROM LivEstMovimento
                                WHERE Data < to_date(ParData, 'dd/mm/yyyy')
                                  AND Produto = ParProduto
                                  AND Empresa = ParEmpresa
                                  AND FinalCM > 0)
                          AND LivEstMovimento.Empresa = ParEmpresa
                          AND LivEstMovimento.Produto = ParProduto);
            Exception
               When No_Data_Found Then
                  vFinalCM := 0; ---> teste gustavo
            end;
            EstoqueIniQtd := R1.Final;
            EstoqueIniUni := R1.FinalCM;
            EstoqueIniVlr := R1.FinalTotal;
            if EstoqueIniUni = 0 then
               EstoqueIniUni := vFinalCM;
            end if;
         End If;
         --Alimentando parametros de saída
         pEstoqueQtd := EstoqueIniQtd;
         pEstoqueUni := EstoqueIniUni;
         pEstoqueVlr := EstoqueIniVlr;
      End Loop;
   else
      EstoqueData    := '00/00/0000';
      EstoqueDataFin := '00/00/0000';
      EstoqueFimQtd  := 0;
      EstoqueFimUni  := 0;
      EstoqueFimVlr  := 0;
      For R1 In (SELECT Data
                       ,Final
                       ,FinalCM
                       ,FinalTotal
                   FROM (SELECT *
                           FROM (SELECT LivEstMovimento.Data       AS Data
                                       ,EstMovimentoTipo.Codigo    AS Codigo
                                       ,LivEstMovimento.Registro   AS Registro
                                       ,LivEstMovimento.Gems       AS Gems
                                       ,LivEstMovimento.Final      AS Final
                                       ,LivEstMovimento.FinalCM    AS FinalCM
                                       ,LivEstMovimento.FinalTotal AS FinalTotal
                                   FROM LivEstMovimento
                                       ,EstMovimentoTipo
                                  WHERE LivEstMovimento.Tipo =
                                        EstMovimentoTipo.Tipo
                                    AND LivEstMovimento.Produto = Produto
                                    AND LivEstMovimento.Empresa = Empresa
                                    AND LivEstMovimento.Data IN
                                        (SELECT MAX(Data)
                                           FROM LivEstMovimento
                                          WHERE Data <=
                                                to_Date(Trunc(Sysdate)
                                                       ,'dd/mm/yyyy')
                                            AND Produto = Produto
                                            AND Empresa = Empresa))
                          ORDER BY Data     DESC
                                  ,Codigo   DESC
                                  ,Registro DESC
                                  ,Gems     DESC)
                  WHERE ROWNUM = 1)
      Loop
         EstoqueData    := to_Char(vData, 'dd/mm/yyyy');
         EstoqueDataFin := to_Char(vData, 'dd/mm/yyyy');
         EstoqueFimQtd  := vFinal;
         EstoqueFimUni  := vFinalCM;
         EstoqueFimVlr  := vFinalTotal;
         --Alimentando parametros de saída
         pEstoqueQtd := EstoqueFimQtd;
         pEstoqueUni := EstoqueFimUni;
         pEstoqueVlr := EstoqueFimVlr;
      End Loop;
   end if;
end VerEstoque;
/

GRANT EXECUTE ON verestoque TO rol_linner;
