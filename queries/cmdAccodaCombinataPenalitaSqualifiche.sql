INSERT INTO CombinataPenalitaSqualifiche (
  IdGaraLocalità, Categoria, TempoGara,
  OreG, MinG, SecG, CentG
)
SELECT
  MeetingIscrizioni.IdGaraLocalità,
  Categorie.Categoria,
  Round(
    Max(
      [meetingIscrizioni]![TempoGara] + [Località]![PenalitaSqualifica]
    ),
    2
  ) AS TempoGara,
  Format(
    Int([TempoGara] / 3600),
    "0"
  ) AS OreG,
  Format(
    Int(
      ([tempogara] - [oreg] * 3600) / 60
    ),
    "00"
  ) AS MinG,
  Format(
    Int(
      [Tempogara] - [oreg] * 3600 - [ming] * 60
    ),
    "00"
  ) AS SecG,
  Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS CentG
FROM
  Località
  INNER JOIN (
    (
      (
        MeetingAtleti
        INNER JOIN Categorie ON (
          MeetingAtleti.Sesso = Categorie.Sesso
        )
        AND (
          MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
        )
        AND (
          MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
        )
      )
      INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    )
    INNER JOIN MeetingIscrizioni ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (MeetingIscrizioni.IdCombinata) > 0
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità,
  Categorie.Categoria;
