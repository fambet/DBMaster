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
  QryEsportaRisultati.TempoGaraTxt,
  QryEsportaRisultati.CodSocietà,
  QryEsportaRisultati.NomeSocietà,
  QryEsportaRisultati.Staffetta,
  QryEsportaRisultati.Categoria
FROM
  QryEsportaRisultati
WHERE
  (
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
