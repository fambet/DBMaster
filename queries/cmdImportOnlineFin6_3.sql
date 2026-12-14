UPDATE
  (
    (
      (
        ImportaIscrizioni
        INNER JOIN MeetingAtleti ON ImportaIscrizioni.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON ImportaIscrizioni.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON ImportaIscrizioni.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
  )
  INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON ImportaIscrizioni.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
SET
  ImportaIscrizioni.Categoria = catstaffetta(
    (
      DatePart(
        "yyyy", [forms]![LocalitàDati]![DataManifestazione]
      ) - [MeetingAtleti]![AnnoNascita]
    ) +(
      DatePart(
        "yyyy", [forms]![LocalitàDati]![DataManifestazione]
      ) - [MeetingAtleti_1]![AnnoNascita]
    ) +(
      DatePart(
        "yyyy", [forms]![LocalitàDati]![DataManifestazione]
      ) - [MeetingAtleti_2]![AnnoNascita]
    ) +(
      DatePart(
        "yyyy", [forms]![LocalitàDati]![DataManifestazione]
      ) - [MeetingAtleti_3]![AnnoNascita]
    )
  );
