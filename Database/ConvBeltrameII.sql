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
UPDATE vendapedido SET registro = EMPRESA||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) <> EMPRESA;
COMMIT;

UPDATE vendapedido SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedido SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedido SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedido SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedido SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedido SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedido SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;


UPDATE vendapedidofiscais SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedidofiscais SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedidofiscais SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedidofiscais SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedidofiscais SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedidofiscais SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedidofiscais SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;

UPDATE vendapedidoitem SET registro = 'A1'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '01';
UPDATE vendapedidoitem SET registro = 'A2'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '02';
UPDATE vendapedidoitem SET registro = 'A3'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '03';
UPDATE vendapedidoitem SET registro = 'A4'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '04';
UPDATE vendapedidoitem SET registro = 'A6'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '06';
UPDATE vendapedidoitem SET registro = 'A7'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '07';
UPDATE vendapedidoitem SET registro = 'A8'||SubStr(REGISTRO,3) WHERE SubStr(REGISTRO,1,2) = '08';
COMMIT;



