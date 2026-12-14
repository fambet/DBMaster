SELECT
  Ricevute.*,
  Regioni.Straniera,
  Regioni.DescNazione,
  Regioni.Regione,
  Località.DataManifestazione,
  Configurazioni.TestoFissoRicevuta,
  Società_1.Società AS Organizzazione
FROM
  (
    (
      Località
      INNER JOIN Società AS Società_1 ON Località.Organizzazione = Società_1.CodSocietà
    )
    INNER JOIN (
      (
        Ricevute
        INNER JOIN Società ON Ricevute.CodSocietà = Società.CodSocietà
      )
      INNER JOIN Regioni ON Società.Regione = Regioni.Codice
    ) ON Località.IdLocalità = Ricevute.Idlocalità
  ),
  Configurazioni
WHERE
  (
    (
      (Ricevute.Società) Like IIf(
        [forms]![Ricevute]![SelezioneDaElenco],
        [Forms]![Ricevute]![CercaSocietà],
        '*' & [Forms]![Ricevute]![CercaSocietà] & '*'
      )
    )
    AND (
      (Ricevute.Idlocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
