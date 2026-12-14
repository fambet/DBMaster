SELECT
  Località.Località,
  Max(LocalitàTurni.DataI) AS DataGara
FROM
  (
    (
      LocalitàTurni
      INNER JOIN GareLocalità ON (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
      AND (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
    )
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  )
GROUP BY
  Località.Località
ORDER BY
  Max(LocalitàTurni.DataI) DESC;
