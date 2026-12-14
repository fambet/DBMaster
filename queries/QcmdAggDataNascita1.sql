UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON [IscrittiAtletiTemp].[CodiceAtleta] = [MeetingAtleti].[CodiceAtleta]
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
    And (
      Not (
        [IscrittiAtletiTemp].[CodiceAtleta]
      ) Is Null
    )
  );
