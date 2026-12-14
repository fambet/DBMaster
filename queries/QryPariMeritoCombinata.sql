SELECT
  Combinata.IdCombinata,
  MeetingAtleti.TipoAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  Combinata.ClCombinata AS Piazzamento,
  Count(Combinata.CodiceAtleta) AS PariMerito
FROM
  Società
  INNER JOIN (
    (
      Categorie
      INNER JOIN MeetingAtleti ON (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
    )
    INNER JOIN (
      (
        Località
        INNER JOIN MeetingIscritti ON (
          Località.IdLocalità = MeetingIscritti.IdLocalità
        )
        AND (
          MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
        )
      )
      INNER JOIN Combinata ON Località.IdLocalità = Combinata.IdLocalità
    ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Combinata.PunteggioCombinata) > 1
    )
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione], "Tos"
      )
    )
    AND (
      (Combinata.IdLocalità) = [IdLocalitaImp]
    )
  )
GROUP BY
  Combinata.IdCombinata,
  MeetingAtleti.TipoAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  Combinata.ClCombinata
HAVING
  (
    (
      (Categorie.Categoria) Is Not Null
    )
    AND (
      (
        Count(Combinata.CodiceAtleta)
      ) > 1
    )
  );
