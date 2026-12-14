SELECT
  Count(
    [MeetingIscrizioni].[CodiceAtleta]
  ) AS Presenti
FROM
  MeetingIscritti
  INNER JOIN (
    GareLocalità
    INNER JOIN MeetingIscrizioni ON [GareLocalità].[IdGaraLocalità] = [MeetingIscrizioni].[IdGaraLocalità]
  ) ON (
    [MeetingIscritti].[IdLocalità] = [MeetingIscrizioni].[IdLocalità]
  )
  AND (
    [MeetingIscritti].[CodiceAtleta] = [MeetingIscrizioni].[CodiceAtleta]
  )
WHERE
  (
    (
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
  )
GROUP BY
  [MeetingIscritti].[Assente]
HAVING
  (
    (
      (MeetingIscritti.Assente) = No
    )
  );
