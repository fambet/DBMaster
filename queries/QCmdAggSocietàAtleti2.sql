UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON (
    [IscrittiAtletiTemp].[Atleta] = [MeetingAtleti].[Atleta]
  )
  AND (
    [IscrittiAtletiTemp].[Sesso] = [MeetingAtleti].[Sesso]
  )
  AND (
    [IscrittiAtletiTemp].[Anno] = [MeetingAtleti].[AnnoNascita]
  )
SET
  MeetingAtleti.CodSocietà = [IscrittiAtletiTemp]![CodSocietà]
WHERE
  (
    (
      ([MeetingAtleti].[CodSocietà]) = DLookUp("CodiceFittizio", "DimCodici")
    )
  );
