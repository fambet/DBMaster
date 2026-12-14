SELECT
  Count(
    [MeetingIscrizioni].[CodiceAtleta]
  ) AS RisultatiInseriti
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON [GareLocalità].[IdGaraLocalità] = [MeetingIscrizioni].[IdGaraLocalità]
WHERE
  (
    (
      (
        [MeetingIscrizioni].[EsitoGara]
      ) <> 2
    )
    And (
      ([GareLocalità].[IdLocalità]) = [forms]![impostalocalitàmeeting]![cercalocalità]
    )
    And (
      (
        [GareLocalità].[IdGaraLocalità]
      ) = IIf(
        [Forms]![RisultatiConRegistrazione]![SelezioneGara] = 0,
        [MeetingIscrizioni]![IdGaraLocalità],
        [Forms]![RisultatiConRegistrazione]![SelezioneGara]
      )
    )
  );
