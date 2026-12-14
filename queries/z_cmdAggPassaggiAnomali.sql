UPDATE
  Passaggi
SET
  Passaggi.NumPassaggio = 2,
  Passaggi.Distanza = 100
WHERE
  (
    (
      (Passaggi.Registrazione) In (
        SELECT
          Registrazione
        FROM
          z_qryPassaggiAnomali
      )
    )
  );
