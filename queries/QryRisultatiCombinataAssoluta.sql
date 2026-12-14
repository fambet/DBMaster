SELECT
  Combinata.IdCombinata,
  MeetingAtleti.Sesso,
  [MeetingAtleti]![TipoAtleta] AS Categoria,
  Combinata.TempoCombinata AS TempoGara,
  Combinata.ClCombinata AS Piazzamento,
  Società.CodRegSocietà
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        Categorie
        INNER JOIN MeetingAtleti ON (
          Categorie.Sesso = MeetingAtleti.Sesso
        )
        AND (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
        AND (
          Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
        )
      )
      INNER JOIN (
        Località
        INNER JOIN Combinata ON Località.IdLocalità = Combinata.IdLocalità
      ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
    ) ON (
      MeetingIscritti.IdLocalità = Combinata.IdLocalità
    )
    AND (
      MeetingIscritti.CodiceAtleta = Combinata.CodiceAtleta
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodRegSocietà],
        DLookUp("Regione", "ParametriLoc")
      )
    )
    AND (
      (Combinata.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
ORDER BY
  Combinata.IdCombinata,
  MeetingAtleti.Sesso,
  [MeetingAtleti]![TipoAtleta],
  Combinata.TempoCombinata;
