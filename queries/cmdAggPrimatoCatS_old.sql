UPDATE
  LocalitàTurni
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
SET
  MeetingIscrizioni.PrimatoCat = [Categorie]![Categoria]
WHERE
  (
    (
      (Categorie.AnnoNascita) = IIf(
        [Categorie]![AnnoRif] = DatePart("yyyy", [LocalitàTurni]![DataI]),
        [MeetingAtleti]![AnnoNascita],
        [MeetingAtleti]![AnnoNascita] + 1
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.CodiceAtleta) = [Forms]![MeetingIscrizioni]![CodiceAtleta]
    )
  );
