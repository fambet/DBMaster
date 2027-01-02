INSERT INTO ScartiEspFedernuoto (
  CodiceGara, CodiceAtleta, AtletaTxt,
  AnnoNascita, Gara, TempoGaraTxt,
  CodSocietà, NomeSocietà, Staffetta,
  Categoria
)
SELECT
  QryEsportaRisultati.CodiceGara,
  QryEsportaRisultati.CodiceAtleta,
  QryEsportaRisultati.AtletaTxt,
  QryEsportaRisultati.AnnoNascita,
  QryEsportaRisultati.Gara,
  Left(
    Nz(
      [QryEsportaRisultati]![TempoGaraTxt],
      ""
    ),
    10
  ) AS TempoGaraTxt,
  QryEsportaRisultati.CodSocietà,
  QryEsportaRisultati.NomeSocietà,
  QryEsportaRisultati.Staffetta,
  QryEsportaRisultati.Categoria
FROM
  (
    QryEsportaRisultati
    INNER JOIN Società ON QryEsportaRisultati.CodSocietà = Società.CodSocietà
  )
  INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice
WHERE
  (
    (
      (
        QryEsportaRisultati.CodiceAtleta
      ) Like "*X*"
    )
    AND (
      (
        QryEsportaRisultati.TrasferimentoFin
      ) = True
    )
    AND (
      (Regioni.Nazionale) = 1
    )
  )
  OR (
    (
      (QryEsportaRisultati.CodSocietà) Like "*x*"
    )
    AND (
      (
        QryEsportaRisultati.TrasferimentoFin
      ) = True
    )
    AND (
      (Regioni.Nazionale) = 1
    )
  )
  OR (
    (
      (QryEsportaRisultati.CodiceGara) Is Null
      Or (QryEsportaRisultati.CodiceGara) = ""
    )
    AND (
      (
        QryEsportaRisultati.TrasferimentoFin
      ) = True
    )
  );
