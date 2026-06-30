----------------------------------------------------------------------------------------------------------------------
---------------------------------- LIVESTMIXFISCAL.Sql - 13/08/2013 ---------------------------------------------
----------------------------------------------------------------------------------------------------------------------
ALTER TABLE LIVESTMIXFISCAL ADD(MESANO VARCHAR2(4))

ALTER TABLE LIVESTMIXFISCAL DROP CONSTRAINT UK_LIVESTMIXFISCAL_CHA

DROP INDEX UK_LIVESTMIXFISCAL_CHA

ALTER TABLE LIVESTMIXFISCAL
ADD CONSTRAINT UK_LIVESTMIXFISCAL_CHAM UNIQUE (CODIGO, EMPRESA, MESANO)
USING INDEX 
TABLESPACE INDICES
