INSERT INTO ClassificaIndividualeFiltro (
  CodiceAtleta, Atleta, Sesso, Categoria,
  IdGara, TempoGara, Punteggio, MinG,
  SecG, CentG, IdgaraLocalità, IdLocalità
)
SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.IdGara,
  MeetingIscrizioni.TempoGara,
  Format(
    [MeetingIscrizioni]![PuntiTab],
    "Standard"
  ) AS Punteggio,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.IdLocalità
FROM
  (
    Società
    INNER JOIN (
      (
        (
          MeetingIscrizioni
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
      )
      LEFT JOIN ClassificaIndividuale_MiglioriPunteggi ON (
        MeetingIscrizioni.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta
      )
      AND (
        MeetingIscrizioni.IdLocalità = ClassificaIndividuale_MiglioriPunteggi.IdLocalità
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  LEFT JOIN ClassificaIndividuale_MiglioriPunteggi AS ClassificaIndividuale_MiglioriPunteggi_1 ON (
    MeetingIscrizioni.IdGara = ClassificaIndividuale_MiglioriPunteggi_1.IdGara
  )
  AND (
    MeetingIscrizioni.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi_1.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.IdGara) Not Like "25*"
    )
    AND (
      (
        Format(
          [MeetingIscrizioni]![PuntiTab],
          "Standard"
        )
      ) > 0
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi.IdLocalità
      ) Is Null
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta
      ) Is Null
    )
    AND (
      (Società.Regione) = "tos"
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi_1.CodiceAtleta
      ) Is Null
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi_1.IdGara
      ) Is Null
    )
  )
ORDER BY
  Format(
    [MeetingIscrizioni]![PuntiTab],
    "Standard"
  ) DESC;
