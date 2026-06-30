-----------------------------------------------------------------------------------------------------
UPDATE vendapedido SET registro = EMPRESA||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) <> EMPRESA;
COMMIT;
-----------------------------------------------------------------------------------------------------
UPDATE vendapedido SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedido SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedido SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedido SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedido SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedido SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedido SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;
-----------------------------------------------------------------------------------------------------
UPDATE vendapedidofiscais SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedidofiscais SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedidofiscais SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedidofiscais SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedidofiscais SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedidofiscais SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedidofiscais SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;
-----------------------------------------------------------------------------------------------------
UPDATE vendapedidoitem SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedidoitem SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedidoitem SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedidoitem SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedidoitem SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedidoitem SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedidoitem SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;
-----------------------------------------------------------------------------------------------------
create TABLE vendapedidodo_conv (
  EMPRESA           VARCHAR2(2)  NULL,
  REGISTRO          VARCHAR2(8)  NULL,
  NEW               VARCHAR2(8)  NULL)
TABLESPACE DADOS;
-----------------------------------------------------------------------------------------------------
CREATE INDEX vendapedidodo_conv_ee  ON vendapedidodo_conv (empresa)          TABLESPACE INDICES COMPUTE STATISTICS;
CREATE INDEX vendapedidodo_conv_Rg  ON vendapedidodo_conv (REGISTRO)         TABLESPACE INDICES COMPUTE STATISTICS;
CREATE INDEX vendapedidodo_conv_Ne  ON vendapedidodo_conv (NEW)              TABLESPACE INDICES COMPUTE STATISTICS;
-----------------------------------------------------------------------------------------------------
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '01' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '02' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '03' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '04' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '06' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '07' ORDER BY Registro;
INSERT INTO  vendapedidodo_conv (Empresa,Registro,NEW) SELECT Empresa,Registro,Empresa||LPad(ROWNUM,6,'0') FROM vendapedido where empresa = '08' ORDER BY Registro;
COMMIT;
-----------------------------------------------------------------------------------------------------
SELECT * FROM vendapedidodo_conv ORDER BY SubStr(NEW,3),empresa;
-----------------------------------------------------------------------------------------------------
--------------------------------------------------------------------------------------------------------------------
UPDATE vendapedido A SET (A.Registro) = (SELECT B.New FROM  vendapedidodo_conv B  WHERE A.Registro = B.Registro) WHERE EXISTS (SELECT 1 FROM vendapedidodo_conv B  WHERE A.Registro = B.Registro);
UPDATE vendapedidofiscais A SET (A.Registro) = (SELECT B.New FROM  vendapedidodo_conv B  WHERE A.Registro = B.Registro) WHERE EXISTS (SELECT 1 FROM vendapedidodo_conv B  WHERE A.Registro = B.Registro);
UPDATE vendapedidoitem A SET (A.Registro) = (SELECT B.New FROM  vendapedidodo_conv B  WHERE A.Registro = B.Registro) WHERE EXISTS (SELECT 1 FROM vendapedidodo_conv B  WHERE A.Registro = B.Registro);
COMMIT;
-----------------------------------------------------------------------------------------------------
SELECT empresa,count(*),Max(SubStr(registro,3)) AS registro
FROM vendapedidodo_conv
GROUP BY empresa
order BY empresa
-----------------------------------------------------------------------------------------------------
SELECT empresa,count(*),Max(SubStr(New,3)) AS registro
FROM vendapedidodo_conv
GROUP BY empresa
order BY empresa
-----------------------------------------------------------------------------------------------------
-----------------------------------------------------------------------------------------------------
SELECT Max(SubStr(Registro,3))+1 AS SEQMin ,999999 AS SeqMax
FROM vendapedido
-----------------------------------------------------------------------------------------------------
SEQMIN SEQMAX
338775 999999

