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
  MeetingIscrizioni.Punteggio,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  MeetingIscrizioni.IdGaraLocalità
FROM
  Società
  INNER JOIN (
    (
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
      LEFT JOIN ClassificaIndividuale_MiglioriPunteggi_Finale ON (
        MeetingIscrizioni.IdGaraLocalità = ClassificaIndividuale_MiglioriPunteggi_Finale.IdgaraLocalità
      )
      AND (
        MeetingIscrizioni.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
      )
    )
    INNER JOIN qryClassificheIndividuale_FiltroIntegraGare ON MeetingAtleti.CodiceAtleta = qryClassificheIndividuale_FiltroIntegraGare.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.IdGara) Not Like "25*"
    )
    AND (
      (MeetingIscrizioni.Punteggio) > 0
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi_Finale.IdgaraLocalità
      ) Is Null
    )
    AND (
      (
        ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
      ) Is Null
    )
    AND (
      (Società.Regione) = "tos"
    )
  )
ORDER BY
  MeetingIscrizioni.Punteggio DESC;
