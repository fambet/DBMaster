SELECT
  MeetingAtleti.Sesso,
  MeetingAtleti.Cognome,
  MeetingAtleti.Nome,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.IdAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà,
  MeetingAtleti.DataNascita,
  MeetingAtleti.DataVisita,
  MeetingAtleti.Aggiornato,
  MeetingAtleti.CodFiscale,
  MeetingAtleti.Veterano,
  MeetingAtleti.CodiceAtletaOld,
  MeetingAtleti.CodiceRegione,
  MeetingAtleti.CodiceIncongruente,
  MeetingAtleti.TipoAtleta
FROM
  MeetingAtleti
WHERE
  (
    (
      (MeetingAtleti.Sesso) In (
        SELECT
          [Sesso]
        FROM
          [MeetingAtleti] As Tmp
        GROUP BY
          [Sesso],
          [Cognome],
          [Nome]
        HAVING
          Count(*) > 1
          And [Cognome] = [MeetingAtleti].[Cognome]
          And [Nome] = [MeetingAtleti].[Nome]
      )
    )
  )
ORDER BY
  MeetingAtleti.Sesso,
  MeetingAtleti.Cognome,
  MeetingAtleti.Nome;
