SELECT
  qryUPerSerieCrono.* INTO SerieCronoAppoggio
FROM
  (
    qryUPerSerieCrono
    INNER JOIN GareLocalità ON qryUPerSerieCrono.IdGaraLocalità = GareLocalità.IdgaraLocalità
  )
  INNER JOIN StampaProgramma ON qryUPerSerieCrono.IdGaraLocalità = StampaProgramma.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
