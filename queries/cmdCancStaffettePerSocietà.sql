DELETE Staffette.*,
[GareLocalità].[IdLocalità],
[Staffette].[CodSocietà],
[Staffette].[EsitoGara]
FROM
  GareLocalità
  INNER JOIN Staffette ON [GareLocalità].[IdGaraLocalità] = [Staffette].[IdGaraLocalità]
WHERE
  (
    (
      ([GareLocalità].[IdLocalità]) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    And (
      ([Staffette].[CodSocietà]) = [Forms]![ImportaIscrizioni]![CodSocietà]
    )
    And (
      ([Staffette].[EsitoGara]) = 2
    )
  );
