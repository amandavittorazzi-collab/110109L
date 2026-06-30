CREATE OR REPLACE TRIGGER TRG_500
   BEFORE INSERT OR DELETE OR UPDATE ON CONTLANCAMENTO
   REFERENCING OLD AS OLD NEW AS NEW
   FOR EACH ROW
DECLARE
   V_SALDOINICIALDEBITE  NUMBER(16, 4);
   V_SALDOINICIALCREDITE NUMBER(16, 4);
   V_SALDOINICIALCCUSTO  NUMBER(16, 4);
   V_DATABASE            DATE;
   V_REDUTOR             VARCHAR2(7);
   V_MESANO              VARCHAR2(4);
   V_SALDOFINAL          NUMBER(16, 4);
BEGIN
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF INSERTING THEN
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.DEBITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :NEW.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :NEW.EMPRESA
                     AND REDUTOR = :NEW.DEBITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :NEW.DEBITE
                           AND EMPRESA = :NEW.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.CREDITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :NEW.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :NEW.EMPRESA
                     AND REDUTOR = :NEW.CREDITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :NEW.CREDITE
                           AND EMPRESA = :NEW.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :NEW.REGISTRO
                          AND DC = 'D')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.DEBITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :NEW.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :NEW.EMPRESA
                        AND REDUTOR = :NEW.DEBITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :NEW.DEBITE
                              AND EMPRESA = :NEW.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :NEW.REGISTRO
                          AND DC = 'C')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.CREDITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :NEW.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :NEW.EMPRESA
                        AND REDUTOR = :NEW.CREDITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :NEW.CREDITE
                              AND EMPRESA = :NEW.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*----------------------------------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALDEBITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.DEBITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      /*----------------------------------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET DEBITO = DEBITO + :NEW.VALOR
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.DEBITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :NEW.EMPRESA
                         AND REDUTOR = :NEW.DEBITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:NEW.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALDEBITE
               ,SALDOFINAL   = V_SALDOINICIALDEBITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALDEBITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALDEBITE := 0;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALCREDITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.CREDITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      /*----------------------------------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET CREDITO = CREDITO + :NEW.VALOR
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.CREDITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :NEW.EMPRESA
                         AND REDUTOR = :NEW.CREDITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:NEW.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALCREDITE
               ,SALDOFINAL   = V_SALDOINICIALCREDITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALCREDITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALCREDITE := 0;
         END;
      END LOOP;
   END IF;
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF DELETING THEN
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:OLD.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :OLD.EMPRESA
               AND REDUTOR = :OLD.DEBITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :OLD.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :OLD.EMPRESA
                     AND REDUTOR = :OLD.DEBITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :OLD.DEBITE
                           AND EMPRESA = :OLD.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:OLD.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :OLD.EMPRESA
               AND REDUTOR = :OLD.CREDITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :OLD.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :OLD.EMPRESA
                     AND REDUTOR = :OLD.CREDITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :OLD.CREDITE
                           AND EMPRESA = :OLD.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :OLD.REGISTRO
                          AND DC = 'D')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:OLD.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :OLD.EMPRESA
                  AND REDUTOR = :OLD.DEBITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :OLD.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :OLD.EMPRESA
                        AND REDUTOR = :OLD.DEBITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :OLD.DEBITE
                              AND EMPRESA = :OLD.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :OLD.REGISTRO
                          AND DC = 'C')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:OLD.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :OLD.EMPRESA
                  AND REDUTOR = :OLD.CREDITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :OLD.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :OLD.EMPRESA
                        AND REDUTOR = :OLD.CREDITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :OLD.CREDITE
                              AND EMPRESA = :OLD.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*----------------------------------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALDEBITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.DEBITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      /*----------------------------------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET DEBITO = DEBITO - :OLD.VALOR
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.DEBITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :OLD.EMPRESA
                         AND REDUTOR = :OLD.DEBITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:OLD.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALDEBITE
               ,SALDOFINAL   = V_SALDOINICIALDEBITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALDEBITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALDEBITE := 0;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALCREDITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.CREDITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      /*----------------------------------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET CREDITO = CREDITO - :OLD.VALOR
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.CREDITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :OLD.EMPRESA
                         AND REDUTOR = :OLD.CREDITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:OLD.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALCREDITE
               ,SALDOFINAL   = V_SALDOINICIALCREDITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALCREDITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALCREDITE := 0;
         END;
      END LOOP;
   END IF;
   /*----------------------------------------------------------------------------------------------------------*/
   /*----------------------------------------------------------------------------------------------------------*/
   IF UPDATING AND
      ((:OLD.VALOR <> :NEW.VALOR) OR (:OLD.DEBITE <> :NEW.DEBITE) OR
      (:OLD.CREDITE <> :NEW.CREDITE) OR
      (TO_CHAR(:OLD.DATA, 'MMRR') <> TO_CHAR(:NEW.DATA, 'MMRR'))) THEN
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.DEBITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :NEW.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :NEW.EMPRESA
                     AND REDUTOR = :NEW.DEBITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :NEW.DEBITE
                           AND EMPRESA = :NEW.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      BEGIN
         V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOFINAL
              FROM CONTPLANOSALDO
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.CREDITE
               AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOFINAL := 0;
         END;
         V_DATABASE := :NEW.DATA;
         LOOP
            IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
               EXIT;
            ELSE
               BEGIN
                  SELECT REDUTOR
                    INTO V_REDUTOR
                    FROM CONTPLANOSALDO
                   WHERE EMPRESA = :NEW.EMPRESA
                     AND REDUTOR = :NEW.CREDITE
                     AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     INSERT INTO CONTPLANOSALDO
                        (REDUTOR
                        ,EMPRESA
                        ,MESANO
                        ,CLASSIFICACAO
                        ,ELEMENTAR
                        ,SALDOINICIAL
                        ,DEBITO
                        ,CREDITO
                        ,SALDOFINAL)
                        SELECT REDUTOR
                              ,EMPRESA
                              ,TO_CHAR(V_DATABASE, 'MMRR')
                              ,CLASSIFICACAO
                              ,ELEMENTAR
                              ,V_SALDOFINAL
                              ,0
                              ,0
                              ,V_SALDOFINAL
                          FROM CONTPLANO
                         WHERE REDUTOR = :NEW.CREDITE
                           AND EMPRESA = :NEW.EMPRESA;
               END;
            END IF;
            V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
         END LOOP;
      END;
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :NEW.REGISTRO
                          AND DC = 'D')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.DEBITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :NEW.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :NEW.EMPRESA
                        AND REDUTOR = :NEW.DEBITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :NEW.DEBITE
                              AND EMPRESA = :NEW.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*----------------------------------------------------------------------------------------------------------*/
      FOR R_CCUSTO IN (SELECT CCUSTO
                         FROM CONTLANCAMENTOCCUSTO
                        WHERE REGISTRO = :NEW.REGISTRO
                          AND DC = 'C')
      LOOP
         BEGIN
            V_DATABASE := ADD_MONTHS(:NEW.DATA, -1);
            BEGIN
               SELECT SALDOFINAL
                 INTO V_SALDOFINAL
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.CREDITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(V_DATABASE, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOFINAL := 0;
            END;
            V_DATABASE := :NEW.DATA;
            LOOP
               IF V_DATABASE > LAST_DAY(SYSDATE+365) THEN
                  EXIT;
               ELSE
                  BEGIN
                     SELECT REDUTOR
                       INTO V_REDUTOR
                       FROM CONTPLANOSALDOCC
                      WHERE EMPRESA = :NEW.EMPRESA
                        AND REDUTOR = :NEW.CREDITE
                        AND CCUSTO = R_CCUSTO.CCUSTO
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
                                 ,R_CCUSTO.CCUSTO
                                 ,CLASSIFICACAO
                                 ,ELEMENTAR
                                 ,V_SALDOFINAL
                                 ,0
                                 ,0
                                 ,V_SALDOFINAL
                             FROM CONTPLANO
                            WHERE REDUTOR = :NEW.CREDITE
                              AND EMPRESA = :NEW.EMPRESA;
                  END;
               END IF;
               V_DATABASE := ADD_MONTHS(V_DATABASE, 1);
            END LOOP;
         END;
      END LOOP;
      /*----------------------------------------------------------------------------------------------------------*/
      /*------------------- ALTERANDO DEBITE OU DATA --------------------------------------*/
      IF :OLD.DEBITE <> :NEW.DEBITE OR :OLD.DATA <> :NEW.DATA THEN
         /*------------------EXCLUINDO DEBITE ----------------------------------------------*/
         FOR R_CCUSTO IN (SELECT CCUSTO
                                ,VALOR
                            FROM CONTLANCAMENTOCCUSTO
                           WHERE REGISTRO = :OLD.REGISTRO
                             AND DC = 'D')
         LOOP
            BEGIN
               SELECT SALDOINICIAL
                 INTO V_SALDOINICIALCCUSTO
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :OLD.EMPRESA
                  AND REDUTOR = :OLD.DEBITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOINICIALCCUSTO := 0;
            END;
            UPDATE CONTPLANOSALDOCC
               SET DEBITO = DEBITO - R_CCUSTO.VALOR
             WHERE EMPRESA = :OLD.EMPRESA
               AND REDUTOR = :OLD.DEBITE
               AND CCUSTO = R_CCUSTO.CCUSTO
               AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
            FOR R_SALDO IN (SELECT ROWID AS ID
                              FROM CONTPLANOSALDOCC
                             WHERE EMPRESA = :OLD.EMPRESA
                               AND REDUTOR = :OLD.DEBITE
                               AND CCUSTO = R_CCUSTO.CCUSTO
                               AND SUBSTR(MESANO, 3, 2) ||
                                   SUBSTR(MESANO, 1, 2) >=
                                   TO_CHAR(:OLD.DATA, 'RRMM')
                             ORDER BY SUBSTR(MESANO, 3, 2) ||
                                      SUBSTR(MESANO, 1, 2))
            LOOP
               UPDATE CONTPLANOSALDOCC
                  SET SALDOINICIAL = V_SALDOINICIALCCUSTO
                     ,SALDOFINAL   = V_SALDOINICIALCCUSTO - DEBITO +
                                     CREDITO
                WHERE ROWID = R_SALDO.ID;
               BEGIN
                  SELECT SALDOFINAL
                    INTO V_SALDOINICIALCCUSTO
                    FROM CONTPLANOSALDOCC
                   WHERE ROWID = R_SALDO.ID;
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     V_SALDOINICIALCCUSTO := 0;
               END;
            END LOOP;
         END LOOP;
         /*------------------INCLUINDO DEBITE ----------------------------------------------*/
         FOR R_CCUSTO IN (SELECT CCUSTO
                                ,VALOR
                            FROM CONTLANCAMENTOCCUSTO
                           WHERE REGISTRO = :NEW.REGISTRO
                             AND DC = 'D')
         LOOP
            BEGIN
               SELECT SALDOINICIAL
                 INTO V_SALDOINICIALCCUSTO
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.DEBITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOINICIALCCUSTO := 0;
            END;
            UPDATE CONTPLANOSALDOCC
               SET DEBITO = DEBITO + R_CCUSTO.VALOR
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.DEBITE
               AND CCUSTO = R_CCUSTO.CCUSTO
               AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
            FOR R_SALDO IN (SELECT ROWID AS ID
                              FROM CONTPLANOSALDOCC
                             WHERE EMPRESA = :NEW.EMPRESA
                               AND REDUTOR = :NEW.DEBITE
                               AND CCUSTO = R_CCUSTO.CCUSTO
                               AND SUBSTR(MESANO, 3, 2) ||
                                   SUBSTR(MESANO, 1, 2) >=
                                   TO_CHAR(:NEW.DATA, 'RRMM')
                             ORDER BY SUBSTR(MESANO, 3, 2) ||
                                      SUBSTR(MESANO, 1, 2))
            LOOP
               UPDATE CONTPLANOSALDOCC
                  SET SALDOINICIAL = V_SALDOINICIALCCUSTO
                     ,SALDOFINAL   = V_SALDOINICIALCCUSTO - DEBITO +
                                     CREDITO
                WHERE ROWID = R_SALDO.ID;
               BEGIN
                  SELECT SALDOFINAL
                    INTO V_SALDOINICIALCCUSTO
                    FROM CONTPLANOSALDOCC
                   WHERE ROWID = R_SALDO.ID;
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     V_SALDOINICIALCCUSTO := 0;
               END;
            END LOOP;
         END LOOP;
      END IF;
      /*------------------- ALTERANDO CREDITE OU DATA -------------------------------------*/
      IF :OLD.CREDITE <> :NEW.CREDITE OR :OLD.DATA <> :NEW.DATA THEN
         /*------------------EXCLUINDO CREDITE----------------------------------------------*/
         FOR R_CCUSTO IN (SELECT CCUSTO
                                ,VALOR
                            FROM CONTLANCAMENTOCCUSTO
                           WHERE REGISTRO = :OLD.REGISTRO
                             AND DC = 'C')
         LOOP
            BEGIN
               SELECT SALDOINICIAL
                 INTO V_SALDOINICIALCCUSTO
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :OLD.EMPRESA
                  AND REDUTOR = :OLD.CREDITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOINICIALCCUSTO := 0;
            END;
            UPDATE CONTPLANOSALDOCC
               SET CREDITO = CREDITO - R_CCUSTO.VALOR
             WHERE EMPRESA = :OLD.EMPRESA
               AND REDUTOR = :OLD.CREDITE
               AND CCUSTO = R_CCUSTO.CCUSTO
               AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
            FOR R_SALDO IN (SELECT ROWID AS ID
                              FROM CONTPLANOSALDOCC
                             WHERE EMPRESA = :OLD.EMPRESA
                               AND REDUTOR = :OLD.CREDITE
                               AND CCUSTO = R_CCUSTO.CCUSTO
                               AND SUBSTR(MESANO, 3, 2) ||
                                   SUBSTR(MESANO, 1, 2) >=
                                   TO_CHAR(:OLD.DATA, 'RRMM')
                             ORDER BY SUBSTR(MESANO, 3, 2) ||
                                      SUBSTR(MESANO, 1, 2))
            LOOP
               UPDATE CONTPLANOSALDOCC
                  SET SALDOINICIAL = V_SALDOINICIALCCUSTO
                     ,SALDOFINAL   = V_SALDOINICIALCCUSTO - CREDITO +
                                     CREDITO
                WHERE ROWID = R_SALDO.ID;
               BEGIN
                  SELECT SALDOFINAL
                    INTO V_SALDOINICIALCCUSTO
                    FROM CONTPLANOSALDOCC
                   WHERE ROWID = R_SALDO.ID;
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     V_SALDOINICIALCCUSTO := 0;
               END;
            END LOOP;
         END LOOP;
         /*------------------INCLUINDO CREDITE ----------------------------------------------*/
         FOR R_CCUSTO IN (SELECT CCUSTO
                                ,VALOR
                            FROM CONTLANCAMENTOCCUSTO
                           WHERE REGISTRO = :NEW.REGISTRO
                             AND DC = 'C')
         LOOP
            BEGIN
               SELECT SALDOINICIAL
                 INTO V_SALDOINICIALCCUSTO
                 FROM CONTPLANOSALDOCC
                WHERE EMPRESA = :NEW.EMPRESA
                  AND REDUTOR = :NEW.CREDITE
                  AND CCUSTO = R_CCUSTO.CCUSTO
                  AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
            EXCEPTION
               WHEN NO_DATA_FOUND THEN
                  V_SALDOINICIALCCUSTO := 0;
            END;
            UPDATE CONTPLANOSALDOCC
               SET CREDITO = CREDITO + R_CCUSTO.VALOR
             WHERE EMPRESA = :NEW.EMPRESA
               AND REDUTOR = :NEW.CREDITE
               AND CCUSTO = R_CCUSTO.CCUSTO
               AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
            FOR R_SALDO IN (SELECT ROWID AS ID
                              FROM CONTPLANOSALDOCC
                             WHERE EMPRESA = :NEW.EMPRESA
                               AND REDUTOR = :NEW.CREDITE
                               AND CCUSTO = R_CCUSTO.CCUSTO
                               AND SUBSTR(MESANO, 3, 2) ||
                                   SUBSTR(MESANO, 1, 2) >=
                                   TO_CHAR(:NEW.DATA, 'RRMM')
                             ORDER BY SUBSTR(MESANO, 3, 2) ||
                                      SUBSTR(MESANO, 1, 2))
            LOOP
               UPDATE CONTPLANOSALDOCC
                  SET SALDOINICIAL = V_SALDOINICIALCCUSTO
                     ,SALDOFINAL   = V_SALDOINICIALCCUSTO - DEBITO +
                                     CREDITO
                WHERE ROWID = R_SALDO.ID;
               BEGIN
                  SELECT SALDOFINAL
                    INTO V_SALDOINICIALCCUSTO
                    FROM CONTPLANOSALDOCC
                   WHERE ROWID = R_SALDO.ID;
               EXCEPTION
                  WHEN NO_DATA_FOUND THEN
                     V_SALDOINICIALCCUSTO := 0;
               END;
            END LOOP;
         END LOOP;
      END IF;
      /*-----------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALDEBITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.DEBITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      /*-----------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET DEBITO = DEBITO - :OLD.VALOR
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.DEBITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :OLD.EMPRESA
                         AND REDUTOR = :OLD.DEBITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:OLD.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALDEBITE
               ,SALDOFINAL   = V_SALDOINICIALDEBITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALDEBITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALDEBITE := 0;
         END;
      END LOOP;
      /*-----------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALCREDITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.CREDITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      /*-----------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET CREDITO = CREDITO - :OLD.VALOR
       WHERE EMPRESA = :OLD.EMPRESA
         AND REDUTOR = :OLD.CREDITE
         AND MESANO = TO_CHAR(:OLD.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :OLD.EMPRESA
                         AND REDUTOR = :OLD.CREDITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:OLD.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALCREDITE
               ,SALDOFINAL   = V_SALDOINICIALCREDITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALCREDITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALCREDITE := 0;
         END;
      END LOOP;
      /*-----------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALDEBITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.DEBITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      /*-----------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET DEBITO = DEBITO + :NEW.VALOR
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.DEBITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :NEW.EMPRESA
                         AND REDUTOR = :NEW.DEBITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:NEW.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALDEBITE
               ,SALDOFINAL   = V_SALDOINICIALDEBITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALDEBITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALDEBITE := 0;
         END;
      END LOOP;
      /*-----------------------------------------------------------------------------------*/
      SELECT SALDOINICIAL
        INTO V_SALDOINICIALCREDITE
        FROM CONTPLANOSALDO
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.CREDITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      /*-----------------------------------------------------------------------------------*/
      UPDATE CONTPLANOSALDO
         SET CREDITO = CREDITO + :NEW.VALOR
       WHERE EMPRESA = :NEW.EMPRESA
         AND REDUTOR = :NEW.CREDITE
         AND MESANO = TO_CHAR(:NEW.DATA, 'MMRR');
      FOR R_SALDO IN (SELECT ROWID AS ID
                        FROM CONTPLANOSALDO
                       WHERE EMPRESA = :NEW.EMPRESA
                         AND REDUTOR = :NEW.CREDITE
                         AND SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2) >=
                             TO_CHAR(:NEW.DATA, 'RRMM')
                       ORDER BY SUBSTR(MESANO, 3, 2) || SUBSTR(MESANO, 1, 2))
      LOOP
         UPDATE CONTPLANOSALDO
            SET SALDOINICIAL = V_SALDOINICIALCREDITE
               ,SALDOFINAL   = V_SALDOINICIALCREDITE - DEBITO + CREDITO
          WHERE ROWID = R_SALDO.ID;
         BEGIN
            SELECT SALDOFINAL
              INTO V_SALDOINICIALCREDITE
              FROM CONTPLANOSALDO
             WHERE ROWID = R_SALDO.ID;
         EXCEPTION
            WHEN NO_DATA_FOUND THEN
               V_SALDOINICIALCREDITE := 0;
         END;
      END LOOP;
   END IF;
EXCEPTION
   WHEN OTHERS THEN
      RAISE_APPLICATION_ERROR(-20000
                             ,'ERRO NA TRIGGER TRG_500 - ' || SQLERRM);
END;



