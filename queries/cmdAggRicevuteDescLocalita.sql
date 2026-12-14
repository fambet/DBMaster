UPDATE
  Località
  INNER JOIN Ricevute ON Località.IdLocalità = Ricevute.Idlocalità
SET
  Ricevute.DescLocalità = [Località]![Descrizione]
WHERE
  (
    (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
