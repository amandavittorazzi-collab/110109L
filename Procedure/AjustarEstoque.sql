CREATE OR REPLACE procedure AjustarEstoque(Empresa In VarChar2
                                          ,Produto In VarChar2
                                          ,Data    In VarChar2) is
   EstoqueEmpresa  VarChar2(75);
   EstoqueProduto  VarChar2(75);
   EstoqueDataBase VarChar2(75);
   EstoqueIniQtd   Numeric(17, 3);
   EstoqueIniUni   Numeric(17, 3);
   EstoqueIniVlr   Numeric(17, 3);
   Saldo           Numeric(17, 3);
   SaldoCM         Numeric(17, 3);
   SaldoTotal      Numeric(17, 3);
   vUpdate         VarChar2(1024);
   v_LinhasUpdate  Numeric(15);
   v_CursorUpdate  Numeric(15);
   vUnitario       Numeric(17, 3);
   vCusto          Numeric(17, 3);
   SaldoIni        Numeric(17, 3);
   SaldoIniCM      Numeric(17, 3);
   SaldoIniTotal   Numeric(17, 3);
   SaldoAnt        Numeric(17, 3);
   CustoTotal      Numeric(17, 3);
   vChave          VarChar2(10);
begin
   EstoqueEmpresa  := Empresa;
   EstoqueProduto  := Produto;
   EstoqueDataBase := Data;
   --Chamada da procedure
   VerEstoque(EstoqueEmpresa
             ,EstoqueProduto
             ,EstoqueDataBase
             ,'I'
             ,Saldo
             ,SaldoCM
             ,SaldoTotal);

   Saldo      := Nvl(Saldo, 0);
   SaldoCM    := Nvl(SaldoCM, 0);
   SaldoTotal := Nvl(SaldoTotal, 0);

   EstoqueIniQtd := Saldo;
   EstoqueIniUni := SaldoCM;
   EstoqueIniVlr := SaldoTotal;
   --Inicializa variaveis
   SaldoIni      := Saldo;
   SaldoIniCM    := SaldoCM;
   SaldoIniTotal := SaldoTotal;
   FOR R1 IN (SELECT LivEstMovimento.ROWID      AS PosROWID
                    ,LivEstMovimento.Empresa    AS Empresa
                    ,LivEstMovimento.Data       AS Data
                    ,LivEstMovimento.Registro   AS Registro
                    ,LivEstMovimento.Gems       AS Gems
                    ,LivEstMovimento.Produto    AS Produto
                    ,LivEstMovimento.Tipo       AS Tipo
                    ,LivEstMovimento.Quantidade AS Quantidade
                    ,LivEstMovimento.Unitario   AS Unitario
                    ,LivEstMovimento.Custo      AS Custo
                FROM LivEstMovimento
                    ,EstMovimentoTipo
               WHERE LivEstMovimento.Tipo = EstMovimentoTipo.Tipo
                 AND LivEstMovimento.Empresa = EstoqueEmpresa
                 AND LivEstMovimento.Produto = EstoqueProduto
                 AND LivEstMovimento.Data >=
                     to_Date(EstoqueDataBase, 'dd/mm/yyyy')
               ORDER BY LivEstMovimento.Empresa
                       ,LivEstMovimento.Data
                       ,EstMovimentoTipo.Codigo
                       ,LivEstMovimento.Gems
                       ,LivEstMovimento.Registro)
   loop
      vCusto    := R1.Custo;
      vUnitario := R1.Unitario;
      If (R1.Tipo = 'COMPRAS') Then
         SaldoAnt := Saldo;
         Saldo    := Saldo + R1.Quantidade;
         If SaldoAnt > 0 Then
            CustoTotal := R1.Quantidade * R1.Custo;
            SaldoTotal := SaldoTotal + CustoTotal;
            SaldoCM    := SaldoTotal / Saldo;
         Else
            CustoTotal := R1.Quantidade * R1.Custo;
            SaldoTotal := Saldo * R1.Custo;
            SaldoCM    := R1.Custo;
         End If;
      End If;
      If (R1.Tipo = 'ENTR.BONIF') Then
         SaldoAnt := Saldo;
         Saldo    := Saldo + R1.Quantidade;
         If SaldoAnt > 0 Then
            CustoTotal := R1.Quantidade * R1.Custo;
            SaldoTotal := SaldoTotal + 0;
            SaldoCM    := SaldoTotal / Saldo;
         Else
            CustoTotal := R1.Quantidade * R1.Custo;
            SaldoTotal := Saldo * R1.Custo;
            SaldoCM    := R1.Custo;
         End If;
      End If;
      If (R1.Tipo = 'TR.ENTRADA') Then
           SaldoAnt := Saldo;
         Saldo    := Saldo + R1.Quantidade;
         vCusto   := SaldoCM;
         If SaldoAnt > 0 Then
            CustoTotal := R1.Quantidade * R1.Custo;
            SaldoTotal := SaldoTotal + CustoTotal;
            SaldoCM    := SaldoTotal / Saldo;
         Else
            CustoTotal := R1.Quantidade * R1.Unitario;
            SaldoTotal := Saldo * R1.Unitario;
            SaldoCM    := R1.Unitario;
         End If;
       End If;
      If (R1.Tipo = 'ENTR.DVS') Then
         Saldo      := Saldo + R1.Quantidade;
         vUnitario  := R1.Unitario;
         vCusto     := R1.Unitario;
         CustoTotal := R1.Quantidade * R1.Custo;
         SaldoTotal := Saldo * SaldoIniCM;
         SaldoCM    := SaldoIniCM;
        End If;
      If (R1.Tipo = 'INVENTARIO') Then
         Saldo  := R1.Quantidade;
         vCusto := R1.Unitario;
         If Saldo > 0 Then
           if R1.Custo = 0 and R1.Unitario <> 0 then
             CustoTotal := R1.Quantidade * R1.Unitario;
           else
              CustoTotal := R1.Quantidade * R1.Custo;
           end if;
            SaldoTotal := R1.Custo * R1.Quantidade;
            SaldoCM    := SaldoTotal / Saldo;
         Else
            CustoTotal := 0;
            SaldoTotal := 0;
            SaldoCM    := 0;
         End If;
      End If;
      If (R1.Tipo = 'SAIDA.FAT') Or (R1.Tipo = 'SAIDA.DIR') Then
         Saldo      := Saldo - R1.Quantidade;
         vUnitario  := R1.Unitario;
         vCusto     := R1.Unitario;
         CustoTotal := R1.Quantidade * R1.Custo;
         SaldoTotal := Saldo * SaldoIniCM;
         SaldoCM    := SaldoIniCM;
      End If;
      If (R1.Tipo = 'TR.SAIDA') Or (R1.Tipo = 'SAIDA.DVS') Or
         (R1.Tipo = 'DEVOLUÇÃO') Then
         Saldo      := Saldo - R1.Quantidade;
         vUnitario  := R1.Unitario;
         vCusto     := Abs(SaldoCM);
         CustoTotal := R1.Quantidade * R1.Custo;
         SaldoTotal := Saldo * SaldoIniCM;
         SaldoCM    := SaldoIniCM;
      End If;
      Select Lpad(LIVESTMOVIMENTO_SEQ.NEXTVAL, 10, '0')
        Into vChave
        From Dual;
      vUpdate        := 'UPDATE LivEstMovimento SET ';
      vUpdate        := vUpdate || ' Registro  = ' || '''' || vChave || '''' || ',';
      vUpdate        := vUpdate || ' Inicial = ' ||
                        Cast(SaldoIni as VarChar2) || ',';
      vUpdate        := vUpdate || ' InicialCM = ' ||
                        Cast(SaldoIniCM as VarChar2) || ',';
      vUpdate        := vUpdate || ' InicialTotal = ' ||
                        Cast(SaldoIniTotal as VarChar2) || ',';
      vUpdate        := vUpdate || ' Unitario = ' ||
                        Cast(vUnitario as VarChar2) || ',';
      vUpdate        := vUpdate || ' Custo = ' || Cast(vCusto as VarChar2) || ',';
      vUpdate        := vUpdate || ' CustoTotal = ' ||
                        Cast(CustoTotal as VarChar2) || ',';
      vUpdate        := vUpdate || ' Final = ' || Cast(Saldo as VarChar2) || ',';
      vUpdate        := vUpdate || ' FinalCM = ' ||
                        Cast(SaldoCM as VarChar2) || ',';
      vUpdate        := vUpdate || ' FinalTotal = ' ||
                        Cast(SaldoTotal as VarChar2) || ',';
      vUpdate        := vUpdate || ' CustoOk = ' || '''' || 'X' || '''';
      vUpdate        := vUpdate || ' WHERE ';
      vUpdate        := vUpdate || ' ROWID = ' || '''' || R1.PosROWID || '''';
      v_CursorUpdate := dbms_sql.open_cursor;
      dbms_sql.parse(v_CursorUpdate, vUpdate, dbms_sql.native);
      v_LinhasUpdate := dbms_sql.execute(v_CursorUpdate);
      dbms_sql.close_cursor(v_CursorUpdate);
      SaldoIni      := Saldo;
      SaldoIniCM    := SaldoCM;
      SaldoIniTotal := SaldoTotal;
   end loop;
end AjustarEstoque;
/

GRANT EXECUTE ON ajustarestoque TO rol_linner;
