SELECT
  Ricevute.Progressivo
FROM
  Ricevute
WHERE
  (
    (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
