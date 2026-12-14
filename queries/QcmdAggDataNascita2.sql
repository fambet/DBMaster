UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON (
    [IscrittiAtletiTemp].[CodSocietà] = [MeetingAtleti].[CodSocietà]
  )
  AND (
    [IscrittiAtletiTemp].[Anno] = [MeetingAtleti].[AnnoNascita]
  )
  AND (
    [IscrittiAtletiTemp].[Sesso] = [MeetingAtleti].[Sesso]
  )
  AND (
    [IscrittiAtletiTemp].[Atleta] = [MeetingAtleti].[Atleta]
  )
SET
  MeetingAtleti.DataNascita = [IscrittiAtletiTemp]![DataNascita]
WHERE
  (
    (
      ([MeetingAtleti].[DataNascita]) Is Null
    )
    And (
      Not (
        [IscrittiAtletiTemp].[DataNascita]
      ) Is Null
    )
  );
