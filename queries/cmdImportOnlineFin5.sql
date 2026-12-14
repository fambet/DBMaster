UPDATE
  MeetingAtleti
  INNER JOIN ImportOnlineNew ON MeetingAtleti.CodiceAtleta = ImportOnlineNew.CodiceAtleta
SET
  MeetingAtleti.Atleta = [ImportOnlineNew]![Cognome] & " " & [ImportOnlineNew]![Nome],
  MeetingAtleti.Cognome = [ImportOnlineNew]![Cognome],
  MeetingAtleti.Nome = [ImportOnlineNew]![Nome],
  MeetingAtleti.DataNascita = [ImportOnlineNew]![DataNascita],
  MeetingAtleti.CodSocietà = [ImportOnlineNew]![CodiceSocieta],
  MeetingAtleti.Sesso = [ImportOnlineNew]![SessoAtleta],
  MeetingAtleti.AnnoNascita = DatePart(
    "yyyy", [ImportOnlineNew]![DataNascita]
  )
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlineNew]![DataNascita]
        )
      ) > 0
    )
  );
