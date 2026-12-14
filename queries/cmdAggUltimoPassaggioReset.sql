UPDATE
  Passaggi
  INNER JOIN GareLocalità ON Passaggi.IdGaraLocalità = GareLocalità.IdgaraLocalità
SET
  Passaggi.UltimoPassaggio = False
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
