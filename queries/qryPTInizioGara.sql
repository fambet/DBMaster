SELECT
  P.IdManifestazione,
  P.Turno,
  P.IdGara,
  Max(
    IIf(
      P.PosizioneGara = 1, S.InizioPrevisto,
      Null
    )
  ) AS InizioPrevisto,
  Count(*) AS NumeroSerie
FROM
  PTPosizioni AS P
  LEFT JOIN qryPTOrariSerie AS S ON (
    P.IdManifestazione = S.IdManifestazione
  )
  AND (P.Turno = S.Turno)
  AND (P.SerieCrono = S.SerieCrono)
GROUP BY
  P.IdManifestazione,
  P.Turno,
  P.IdGara;
