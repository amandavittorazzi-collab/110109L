CREATE OR REPLACE TRIGGER TRG_200
 AFTER
 INSERT OR UPDATE OR DELETE
 ON CONTLANCAMENTO
 FOR EACH ROW

BEGIN
        IF INSERTING  THEN
            INSERT
            WHEN (
                  OK=0
                 )
            THEN
                  INTO CONTLANCAMENTOALTERADO
                       (
                        EMPRESA,
                        ALTERADO
                       )
                  VALUES
                       (
                        :NEW.EMPRESA,
                        TO_CHAR(:NEW.DATA,'MMRR')
                       )
                 (SELECT COUNT(*) AS OK
                  FROM
                  CONTLANCAMENTOALTERADO
                  WHERE
                  EMPRESA=:NEW.EMPRESA
                  AND
                  ALTERADO= TO_CHAR(:NEW.DATA,'MMRR')
                 );
        END IF;
        IF DELETING  THEN
            INSERT
            WHEN (
                  OK=0
                 )
            THEN
                  INTO CONTLANCAMENTOALTERADO
                       (
                        EMPRESA,
                        ALTERADO
                       )
                  VALUES
                       (
                        :OLD.EMPRESA,
                        TO_CHAR(:OLD.DATA,'MMRR')
                       )
                 (SELECT COUNT(*) AS OK
                  FROM
                  CONTLANCAMENTOALTERADO
                  WHERE
                  EMPRESA=:OLD.EMPRESA
                  AND
                  ALTERADO= TO_CHAR(:OLD.DATA,'MMRR')
                 );
        END IF;
        IF  UPDATING THEN
          IF
             (:OLD.EMPRESA <> :NEW.EMPRESA)
          OR
             (:OLD.DATA <> :NEW.DATA)
          OR
             (:OLD.DEBITE <> :NEW.DEBITE)
          OR
             (:OLD.CREDITE <> :NEW.CREDITE)
          OR
             (:OLD.VALOR<> :NEW.VALOR)
          THEN
            INSERT
            WHEN (
                  OK=0
                 )
            THEN
                  INTO CONTLANCAMENTOALTERADO
                       (
                        EMPRESA,
                        ALTERADO
                       )
                  VALUES
                       (
                        :OLD.EMPRESA,
                        TO_CHAR(:OLD.DATA,'MMRR')
                       )
                 (SELECT COUNT(*) AS OK
                  FROM
                  CONTLANCAMENTOALTERADO
                  WHERE
                  EMPRESA=:OLD.EMPRESA
                  AND
                  ALTERADO= TO_CHAR(:OLD.DATA,'MMRR')
                 );
            INSERT
            WHEN (
                  OK=0
                 )
            THEN
                  INTO CONTLANCAMENTOALTERADO
                       (
                        EMPRESA,
                        ALTERADO
                       )
                  VALUES
                       (
                        :NEW.EMPRESA,
                        TO_CHAR(:NEW.DATA,'MMRR')
                       )
                 (SELECT COUNT(*) AS OK
                  FROM
                  CONTLANCAMENTOALTERADO
                  WHERE
                  EMPRESA=:NEW.EMPRESA
                  AND
                  ALTERADO= TO_CHAR(:NEW.DATA,'MMRR')
                 );
  END IF;
      END IF;
EXCEPTION
  WHEN OTHERS THEN
      RAISE_APPLICATION_ERROR(-20000,'ERRO NA TRIGGER TRG_200 - '||SQLERRM);
END;


