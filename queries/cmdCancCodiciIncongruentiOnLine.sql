UPDATE
  MeetingAtleti
  INNER JOIN IscrittiAtletiTemp ON MeetingAtleti.CodiceAtleta = IscrittiAtletiTemp.CodiceAtleta
SET
  MeetingAtleti.CodiceAtleta = "X" & [MeetingAtleti]![IdAtleta],
  MeetingAtleti.CodiceIncongruente = [IscrittiAtletiTemp]![CodiceAtleta]
WHERE
  (
    (
      (IscrittiAtletiTemp.Atleta) <> [MeetingAtleti]![Atleta]
    )
  );
