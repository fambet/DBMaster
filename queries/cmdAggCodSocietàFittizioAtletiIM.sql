UPDATE
  (
    (
      MeetingAtleti
      INNER JOIN MeetingAtletiImp ON (
        MeetingAtleti.AnnoNascita = MeetingAtletiImp.AnnoNascita
      )
      AND (
        MeetingAtleti.Sesso = MeetingAtletiImp.Sesso
      )
      AND (
        MeetingAtleti.Atleta = MeetingAtletiImp.Atleta
      )
    )
    LEFT JOIN QryAtletiDoppiGen ON MeetingAtleti.CodiceAtleta = QryAtletiDoppiGen.CodiceAtleta
  )
  INNER JOIN Società ON MeetingAtletiImp.CodSocietà = Società.CodSocietà
SET
  MeetingAtleti.CodSocietà = [MeetingAtletiImp]![CodSocietà]
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [forms]![Parametri]![Fittizio]
    )
    AND (
      (QryAtletiDoppiGen.CodiceAtleta) Is Null
    )
  );
