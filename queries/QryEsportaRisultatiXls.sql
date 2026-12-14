SELECT
  QryEsportaRisultati.CodiceAtleta,
  QryEsportaRisultati.AnnoNascita AS Anno,
  QryEsportaRisultati.SessoTxt AS Sesso,
  QryEsportaRisultati.DescCategoria AS Categoria,
  QryEsportaRisultati.AtletaTxt AS Atleta,
  QryEsportaRisultati.NomeSocietà AS Società,
  QryEsportaRisultati.Gara,
  QryEsportaRisultati.TempoGaraTxt AS Tempo,
  QryEsportaRisultati.Piazzamento AS Pos,
  Round([Punteggio], 2) AS Punti,
  Round([Punteggio2], 2) AS Punti2,
  QryEsportaRisultati.PuntiTabTxt AS Punti_Tab,
  QryEsportaRisultati.Regione,
  QryEsportaRisultati.GaraAustraliana
FROM
  (
    QryEsportaRisultati
    INNER JOIN GareLocalità ON QryEsportaRisultati.IdGaraLocalità = GareLocalità.IdGaraLocalità
  )
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (QryEsportaRisultati.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione],
        DLookUp("Regione", "ParametriLoc")
      )
    )
    AND (
      (GareLocalità.Livello) <> "f"
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  QryEsportaRisultati.SessoTxt,
  QryEsportaRisultati.Categoria,
  QryEsportaRisultati.TempoGara,
  QryEsportaRisultati.Piazzamento;
