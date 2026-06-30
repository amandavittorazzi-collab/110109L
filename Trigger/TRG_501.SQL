CREATE OR REPLACE TRIGGER TRG_501
   BEFORE INSERT OR DELETE OR UPDATE ON CONTLANCAMENTOCCUSTO
   REFERENCING OLD AS OLD NEW AS NEW
   FOR EACH ROW
DECLARE
   V_EMPRESA      VARCHAR2(2);
   V_DATA         DATE;
   V_CONTA        VARCHAR2(7);
   V_DC           VARCHAR2(1);
   V_CCUSTO       VARCHAR2(5);
   V_SALDOINICIAL NUMBER(16, 4);
   V_DATABASE     DATE;
   V_REDUTOR      VARCHAR2(7);
   V_MESANO       VARCHAR2(4);
   V_SALDOFINAL   NUMBER(16, 4);
BEGIN
   BEGIN
      SELECT EMPRESA
            ,DATA
            ,DECODE(:OLD.DC, 'D', DEBITE, CREDITE)
            ,:OLD.DC
            ,:OLD.CCUSTO
        INTO V_EMPRESA
            ,V_DATA
            ,V_CONTA
            ,V_DC
            ,V_CCUSTO
        FROM CONTLANCAMENTO
       WHERE REGISTRO = :OLD.REGISTRO;
   EXCEPTION
      WHEN NO_DATA_FOUND THEN
         BEGIN
            SELECT EMPRESA
                  ,DATA
                  ,DECODE(:NEW.DC, 'D', DEBITE, CREDITE)
                  ,:NEW.DC
                  ,:NEW.CCUSTO
              INTO V_EMPRESA
                  ,V_DATA
                  ,V_CONTA
                  ,V_DC
                  ,V_CCUSTO
              FROM CONTLANCAMENTO
             WHERE REGISTRO = :NEW.REGISTRO;
         END;
   END;
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF INSERTING THEN
      BEGIN
         V_DATABASE := ADD_MONTHS(V_DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDOCC
             WHERE EMPRESA = V_EMPRESA
               AND REDUTOR = V_CONTA
               AND CCUSTO = V_CCUSTO
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := V_DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDOCC
                   WHERE EMPRESA = V_EMPRESA
                     AND REDUTOR = V_CONTA
                     AND CCUSTO = V_CCUSTO
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDOCC
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CCUSTO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,V_CCUSTO
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = V_CONTA
                           AND EMPRESA = V_EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*-------------------------------------------------------------------------------------------------*/
      BEGIN
         SELECT SALDOINICIAL
           INTO V_SALDOINICIAL
           FROM CONTPLANOSALDOCC
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      EXCEPTION
         WHEN NO_DATA_FOUND THEN
            V_SALDOINICIAL := 0;
      END;
      /*-------------------------------------------------------------------------------------------------*/
      IF V_DC = 'D' THEN
         UPDATE CONTPLANOSALDOCC
            SET DEBITO = DEBITO + :NEW.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      ELSE
         UPDATE CONTPLANOSALDOCC
            SET CREDITO = CREDITO + :NEW.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      END IF;
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDOCC
                       WHERE EMPRESA = V_EMPRESA
                         AND REDUTOR = V_CONTA
                         AND CCUSTO = V_CCUSTO
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(V_DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDOCC
            SET SALDOINICIAL = V_SALDOINICIAL
               ,SALDOFINAL   = V_SALDOINICIAL - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIAL
              FROM CONTPLANOSALDOCC
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIAL := 0;
         END;
      END LOOP;
   END IF;
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF DELETING THEN
      /*-------------------------------------------------------------------------------------------------*/
      BEGIN
         SELECT SALDOINICIAL
           INTO V_SALDOINICIAL
           FROM CONTPLANOSALDOCC
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      EXCEPTION
         WHEN NO_DATA_FOUND THEN
            V_SALDOINICIAL := 0;
      END;
      /*-------------------------------------------------------------------------------------------------*/
      IF V_DC = 'D' THEN
         UPDATE CONTPLANOSALDOCC
            SET DEBITO = DEBITO - :OLD.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      ELSE
         UPDATE CONTPLANOSALDOCC
            SET CREDITO = CREDITO - :OLD.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      END IF;
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDOCC
                       WHERE EMPRESA = V_EMPRESA
                         AND REDUTOR = V_CONTA
                         AND CCUSTO = V_CCUSTO
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(V_DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDOCC
            SET SALDOINICIAL = V_SALDOINICIAL
               ,SALDOFINAL   = V_SALDOINICIAL - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIAL
              FROM CONTPLANOSALDOCC
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIAL := 0;
         END;
      END LOOP;
   END IF;
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF UPDATING THEN
      BEGIN
         SELECT SALDOINICIAL
           INTO V_SALDOINICIAL
           FROM CONTPLANOSALDOCC
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      EXCEPTION
         WHEN NO_DATA_FOUND THEN
            V_SALDOINICIAL := 0;
      END;
      IF V_DC = 'D' THEN
         UPDATE CONTPLANOSALDOCC
            SET DEBITO = DEBITO - :OLD.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      ELSE
         UPDATE CONTPLANOSALDOCC
            SET CREDITO = CREDITO - :OLD.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      END IF;
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDOCC
                       WHERE EMPRESA = V_EMPRESA
                         AND REDUTOR = V_CONTA
                         AND CCUSTO = V_CCUSTO
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(V_DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDOCC
            SET SALDOINICIAL = V_SALDOINICIAL
               ,SALDOFINAL   = V_SALDOINICIAL - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIAL
              FROM CONTPLANOSALDOCC
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIAL := 0;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         SELECT SALDOINICIAL
           INTO V_SALDOINICIAL
           FROM CONTPLANOSALDOCC
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      EXCEPTION
         WHEN NO_DATA_FOUND THEN
            V_SALDOINICIAL := 0;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      IF V_DC = 'D' THEN
         UPDATE CONTPLANOSALDOCC
            SET DEBITO = DEBITO + :NEW.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      ELSE
         UPDATE CONTPLANOSALDOCC
            SET CREDITO = CREDITO + :NEW.VALOR
          WHERE EMPRESA = V_EMPRESA
            AND REDUTOR = V_CONTA
            AND CCUSTO = V_CCUSTO
            AND MESANO = TO_CHAR(V_DATA, 'MMRR');
      END IF;
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDOCC
                       WHERE EMPRESA = V_EMPRESA
                         AND REDUTOR = V_CONTA
                         AND CCUSTO = V_CCUSTO
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(V_DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDOCC
            SET SALDOINICIAL = V_SALDOINICIAL
               ,SALDOFINAL   = V_SALDOINICIAL - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIAL
              FROM CONTPLANOSALDOCC
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIAL := 0;
         END;
      END LOOP;
   END IF;
EXCEPTION
   WHEN OTHERS THEN
      RAISE_APPLICATION_ERROR(-20000
                             ,'ERRO NA TRIGGER TRG_501 - ' || SQLERRM);
END;



