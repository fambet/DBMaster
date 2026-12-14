SELECT
  Ricevute.Idlocalità,
  Ricevute.DescLocalità,
  Ricevute.CodSocietà,
  Ricevute.Società,
  Ricevute.QuotaPerGara AS Importo,
  Ricevute.Numero,
  Ricevute.ImportoTot,
  Ricevute.DescIscrizione,
  Ricevute.ImportoVersato,
  Regioni.Straniera,
  Regioni.DescNazione,
  Regioni.Regione
FROM
  (
    Ricevute
    INNER JOIN Società ON Ricevute.CodSocietà = Società.CodSocietà
  )
  INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice
WHERE
  (
    (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
