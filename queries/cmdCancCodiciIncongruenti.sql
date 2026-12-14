UPDATE
  (
    MeetingAtleti
    INNER JOIN IscrittiAtletiTemp ON MeetingAtleti.CodiceAtleta = IscrittiAtletiTemp.CodiceAtleta
  )
  INNER JOIN ImportaIscrizioni ON IscrittiAtletiTemp.CodiceAtleta = ImportaIscrizioni.CodiceAtleta
SET
  IscrittiAtletiTemp.CodiceAtleta = Null,
  ImportaIscrizioni.CodiceAtleta = Null
WHERE
  (
    (
      (IscrittiAtletiTemp.Atleta) <> [MeetingAtleti]![Atleta]
    )
  );
