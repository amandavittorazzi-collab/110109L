CREATE OR REPLACE TRIGGER TRG_FCP
 BEFORE INSERT
 ON LIVESTINVITEM
 FOR EACH ROW
DECLARE
   V_ONLINE VARCHAR2(1);
   V_TIPO   VARCHAR2(1);
BEGIN
   SELECT NVL(INTEGRACAOSUPERUS, 'N')
     INTO V_ONLINE
     FROM CADEMPRESAINTEGRACAO
     WHERE ROWNUM = 1;

   SELECT INVMESTP
     INTO V_TIPO
     FROM LIVESTINV
    WHERE REGISTRO = :NEW.REGISTRO;

   IF V_ONLINE = 'X' AND V_TIPO = '9' THEN
      :NEW.ICMSCST := '060';
      :NEW.ICMSDEB := ROUND(:NEW.TOTAL * 4 / 100);
      :NEW.ICMSCRE := ROUND(:NEW.TOTAL * 2 / 100);
   END IF;
EXCEPTION
   WHEN OTHERS THEN
      RAISE_APPLICATION_ERROR(-20000
                             ,'ERRO TRIGGER TRG_FCP - FUNDO DE COMBATE A POBREZA' ||
                              SQLERRM);
END;

----------------------------------------------------------------------------------------------------------------------------
-- EXECUTAR TAMBEM
----------------------------------------------------------------------------------------------------------------------------
CREATE PUBLIC SYNONYM  TRG_FCP FOR TRG_FCP;


