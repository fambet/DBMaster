SELECT DISTINCTROW
  Località.Intervallo,
  GareLocalità.IdGaraLocalità,
  Distanze.Descrizione AS Gara,
  DescSesso.Desc AS Sesso,
  Sum(
    StatisticaMeetingBatterie.Tempo
  ) AS TempoMax,
  Max(
    StatisticaMeetingBatterie.Batteria
  ) AS BatteriaTot,
  Int(
    [TempoMax] / 60 +([BatteriaTot] * [Intervallo] / 60)
  ) + 1 AS TempoTot,
  Max(
    StatisticaMeetingPartecipanti.Partecipanti
  ) AS Partecipanti,
  Int([tempotot] / 60) AS HTot,
  ([Tempotot] Mod 60) AS MinTot
FROM
  Distanze
  INNER JOIN (
    Località
    INNER JOIN (
      DescSesso
      INNER JOIN (
        (
          GareLocalità
          INNER JOIN StatisticaMeetingPartecipanti ON GareLocalità.IdGaraLocalità = StatisticaMeetingPartecipanti.IdGaraLocalità
        )
        INNER JOIN StatisticaMeetingBatterie ON GareLocalità.IdGaraLocalità = StatisticaMeetingBatterie.IdGaraLocalità
      ) ON DescSesso.Sesso = GareLocalità.Sesso
    ) ON Località.IdLocalità = GareLocalità.IdLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Località.Intervallo,
  GareLocalità.IdGaraLocalità,
  Distanze.Descrizione,
  DescSesso.Desc;
