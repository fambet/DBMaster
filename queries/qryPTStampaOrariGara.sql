SELECT
  G.IdManifestazione,
  G.Turno,
  G.IdGara,
  G.InizioPrevisto,
  F.FinePrevista
FROM
  (
    qryPTInizioGara AS G
    LEFT JOIN PTPosizioni AS P ON (
      G.IdManifestazione = P.IdManifestazione
    )
    AND (G.Turno = P.Turno)
    AND (G.IdGara = P.IdGara)
    AND (G.NumeroSerie = P.PosizioneGara)
  )
  LEFT JOIN qryPTOrariSerie AS F ON (
    P.IdManifestazione = F.IdManifestazione
  )
  AND (P.Turno = F.Turno)
  AND (P.SerieCrono = F.SerieCrono);
