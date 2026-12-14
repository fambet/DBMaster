UPDATE
  Località
  INNER JOIN (
    (
      MeetingAtleti
      INNER JOIN Categorie ON (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
    )
    INNER JOIN (
      MeetingIscritti
      INNER JOIN MeetingIscrizioni ON (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
      AND (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
SET
  MeetingIscrizioni.PrimatoCat = [Categorie]![Categoria]
WHERE
  (
    (
      (Categorie.AnnoNascita) = IIf(
        [Categorie]![AnnoRif] = DatePart(
          "yyyy", [Località]![DataManifestazione]
        ),
        [MeetingAtleti]![AnnoNascita],
        [MeetingAtleti]![AnnoNascita] + 1
      )
    )
    AND (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
