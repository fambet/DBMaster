UPDATE
  Ricevute
SET
  Ricevute.QuotaPerGara = 0,
  Ricevute.ImportoTot = 0
WHERE
  (
    (
      (Ricevute.CodSocietà) = [forms]![ImpostaLocalitàMeeting]![Organizzazione]
    )
    AND (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
