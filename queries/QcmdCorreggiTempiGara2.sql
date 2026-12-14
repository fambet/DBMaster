UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON [GareLocalità].[IdGaraLocalità] = [MeetingIscrizioni].[IdGaraLocalità]
SET
  MeetingIscrizioni.TempoGara = [MeetingIscrizioni]![TempoGara] - [MeetingIscrizioni]![BattMareRitardo]
WHERE
  (
    (
      (
        [MeetingIscrizioni].[TempoGara]
      ) > 0
    )
    And (
      ([GareLocalità].[IdLocalità]) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
