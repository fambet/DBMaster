UPDATE
  Ricevute
  INNER JOIN Società ON Ricevute.CodSocietà = Società.CodSocietà
SET
  Ricevute.Società = [Società]![Società],
  Ricevute.DescRicevuta = [Società]![DescRicevuta]
WHERE
  (
    (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
