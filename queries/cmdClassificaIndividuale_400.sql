INSERT INTO ClassificaIndividualeFiltro (
  CodiceAtleta, Atleta, Sesso, Categoria,
  IdGara, TempoGara, Punteggio, MinG,
  SecG, CentG, IdgaraLocalità
)
SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.IdGara,
  MeetingIscrizioni.TempoGara,
  [MeetingIscrizioni]![PuntiTab] AS Punteggio,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  MeetingIscrizioni.IdGaraLocalità
FROM
  Società
  INNER JOIN (
    (
      (
        MeetingIscrizioni
        LEFT JOIN ClassificaIndividuale_MiglioriPunteggi ON (
          MeetingIscrizioni.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta
        )
        AND (
          MeetingIscrizioni.IdGara = ClassificaIndividuale_MiglioriPunteggi.IdGara
        )
      )
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    )
    INNER JOIN Categorie ON (
      MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.IdGara) = "400sl"
      Or (MeetingIscrizioni.IdGara) = "400mx"
      Or (MeetingIscrizioni.IdGara) = "800sl"
      Or (MeetingIscrizioni.IdGara) = "1500sl"
    )
    AND (
      ([MeetingIscrizioni]![PuntiTab]) > 0
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta
      ) Is Null
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi.IdGara
      ) Is Null
    )
    AND (
      (Società.Regione) = [forms]![Parametri]![Regione]
    )
    AND (
      (Categorie.TipoAtleta) = "M"
    )
  )
ORDER BY
  [MeetingIscrizioni]![PuntiTab] DESC;
