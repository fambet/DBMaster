UPDATE
  MeetingAtleti
  LEFT JOIN Categorie ON (
    MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
  )
  AND (
    MeetingAtleti.Sesso = Categorie.Sesso
  )
  AND (
    MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
SET
  MeetingAtleti.TipoAtleta = IIf(
    [MeetingAtleti]![TipoAtleta] = "M",
    "A", "M"
  )
WHERE
  (
    (
      (Categorie.TipoAtleta) Is Null
    )
    AND (
      (Categorie.Sesso) Is Null
    )
    AND (
      (Categorie.AnnoNascita) Is Null
    )
  );
