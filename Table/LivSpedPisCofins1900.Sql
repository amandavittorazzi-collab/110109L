----------------------------------------------------------------------------------------------------------------------
---------------------------------- LivSpedPisCofins1900.Sql - 01/07/2013 ---------------------------------------------
----------------------------------------------------------------------------------------------------------------------



CREATE TABLE LIVSPEDPISCOFINS1900

                          (REGISTRO      VARCHAR2(10) NOT NULL,
                           EMPRESA       VARCHAR2(2)  NOT NULL,
                           DATA          DATE         NOT NULL,
                           MODELO        VARCHAR2(2)  NOT NULL,
                           SERIE         VARCHAR2(4)  NOT NULL,
                           SUBSERIE      VARCHAR2(4),
                           TIPODOC       VARCHAR2(2)  NOT NULL,
                           VALORRECEITA  NUMBER(16,4) NOT NULL,
                           QTDDOCUMENTOS NUMBER(10)   NOT NULL,
                           CST           VARCHAR2(2)  NOT NULL,
                           CFOP          VARCHAR2(4)  NOT NULL,
                           OBSERVACAO    VARCHAR2(1024))
 TABLESPACE DADOS;

ALTER TABLE LIVSPEDPISCOFINS1900  ADD CONSTRAINT PK_LIVSPEDPISCOFINS1900 PRIMARY KEY (REGISTRO) USING INDEX    TABLESPACE INDICES;
ALTER TABLE LIVSPEDPISCOFINS1900  ADD CONSTRAINT FK_LIVSPEDPISCOFINS1900_EMP FOREIGN KEY (EMPRESA)      REFERENCES CADEMPRESA(CODIGO);
ALTER TABLE LIVSPEDPISCOFINS1900  ADD CONSTRAINT FK_LIVSPEDPISCOFINS1900_MOD FOREIGN KEY (MODELO)       REFERENCES COBDOCTIPO(CODIGO);
ALTER TABLE LIVSPEDPISCOFINS1900  ADD CONSTRAINT FK_LIVSPEDPISCOFINS1900_CST FOREIGN KEY (CST)          REFERENCES LIVSTRIBUTARIAPISCOFINS(CODIGO);
ALTER TABLE LIVSPEDPISCOFINS1900  ADD CONSTRAINT FK_LIVSPEDPISCOFINS1900_CFOP FOREIGN KEY (CFOP)          REFERENCES LIVCFOP(CODIGO);
COMMENT ON COLUMN LIVSPEDPISCOFINS1900.TIPODOC IS '(00)Regular (02)Cancelado  (99)Outros';


CREATE PUBLIC SYNONYM  LIVSPEDPISCOFINS1900 FOR LIVSPEDPISCOFINS1900;