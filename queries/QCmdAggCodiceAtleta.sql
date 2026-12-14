UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON (
    IscrittiAtletiTemp.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    IscrittiAtletiTemp.Anno = MeetingAtleti.AnnoNascita
  )
  AND (
    IscrittiAtletiTemp.Sesso = MeetingAtleti.Sesso
  )
  AND (
    IscrittiAtletiTemp.Atleta = MeetingAtleti.Atleta
  )
SET
  MeetingAtleti.CodiceAtleta = [IscrittiAtletiTemp]![CodiceAtleta]
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) <> [IscrittiAtletiTemp]![CodiceAtleta]
    )
    AND (
      (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Not Null
    )
  );
