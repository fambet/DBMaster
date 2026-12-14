UPDATE
  ImportOnlineNew
  INNER JOIN Società ON ImportOnlineNew.CodiceSocieta = Società.CodSocietà
SET
  Società.IntestazioneRicevute = [ImportOnlineNew]![Societa]
WHERE
  (
    (
      (ImportOnlineNew.DataNascitaTxt) <> ""
    )
  );
