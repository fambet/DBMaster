UPDATE
  GareLocalità
  INNER JOIN (
    (
      (
        TempiGara
        INNER JOIN MeetingIscrizioni ON [TempiGara].[Registrazione] = [MeetingIscrizioni].[Registrazione]
      )
      LEFT JOIN TempiGaraIncongruentiConTurnoGara ON [TempiGara].[Registrazione] = [TempiGaraIncongruentiConTurnoGara].[Registrazione]
    )
    LEFT JOIN TempiGaraDuplicati ON [TempiGara].[Registrazione] = [TempiGaraDuplicati].[Registrazione]
  ) ON [GareLocalità].[IdGaraLocalità] = [MeetingIscrizioni].[IdGaraLocalità]
SET
  MeetingIscrizioni.OreG = CInt(
    Left(
      Format([TempiGara]![Tempo], "0000000"),
      1
    )
  ),
  MeetingIscrizioni.MinG = CInt(
    Mid(
      Format([TempiGara]![Tempo], "0000000"),
      2,
      2
    )
  ),
  MeetingIscrizioni.SecG = CInt(
    Mid(
      Format([TempiGara]![Tempo], "0000000"),
      4,
      2
    )
  ),
  MeetingIscrizioni.CentG = Round(
    Right(
      Format([TempiGara]![Tempo], "0000000"),
      2
    ) / 10
  ) * 10,
  MeetingIscrizioni.TempoGara = CInt(
    Left(
      Format([TempiGara]![Tempo], "0000000"),
      1
    )
  ) * 3600 + CInt(
    Mid(
      Format([TempiGara]![Tempo], "0000000"),
      2,
      2
    )
  ) * 60 + CInt(
    Mid(
      Format([TempiGara]![Tempo], "0000000"),
      4,
      2
    )
  ) + Round(
    Right(
      Format([TempiGara]![Tempo], "0000000"),
      2
    ) / 10
  ) / 10,
  MeetingIscrizioni.EsitoGara = 1,
  GareLocalità.Stampato = No
WHERE
  (
    (
      ([TempiGara].[Tempo]) Is Not Null
    )
    And (
      (
        [MeetingIscrizioni].[IdLocalità]
      ) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    And (
      (
        [TempiGaraIncongruentiConTurnoGara].[Registrazione]
      ) Is Null
    )
    And (
      (
        [TempiGaraDuplicati].[Registrazione]
      ) Is Null
    )
  );
