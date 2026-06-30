CREATE OR REPLACE TRIGGER TRG_SPED0175
BEFORE UPDATE
ON CADDESTINATARIO
FOR EACH ROW

BEGIN

  IF NVL(TRIM(:OLD.NOME),'0') <> NVL(TRIM(:NEW.NOME),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '03',
                             :OLD.NOME);
  END IF;
  IF NVL(TRIM(:OLD.IERG),'0') <> NVL(TRIM(:NEW.IERG),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '07',
                             :OLD.IERG);
  END IF;
  IF NVL(TRIM(:OLD.CEP),'0') <> NVL(TRIM(:NEW.CEP),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '08',
                             :OLD.CEP);
  END IF;
  IF NVL(TRIM(:OLD.ENDERECO),'0') <> NVL(TRIM(:NEW.ENDERECO),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '10',
                             :OLD.ENDERECO);
  END IF;
  IF NVL(TRIM(:OLD.NUMERO),'0') <> NVL(TRIM(:NEW.NUMERO),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '11',
                             :OLD.NUMERO);
  END IF;
  IF NVL(TRIM(:OLD.BAIRRO),'0') <> NVL(TRIM(:NEW.BAIRRO),'0') THEN
    INSERT INTO SPED0175     (CODIGO,
                             DATA,
                             CAMPO,
                             OCORRENCIA)
                      VALUES(:OLD.CODIGO,
                             SYSDATE,
                             '13',
                             :OLD.BAIRRO);
  END IF;

EXCEPTION
  WHEN OTHERS THEN
      RAISE_APPLICATION_ERROR(-20000,'ERRO NA TRIGGER TRG_SPED0175 - '||SQLERRM);

END;

