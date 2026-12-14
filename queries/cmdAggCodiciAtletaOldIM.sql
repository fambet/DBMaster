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
  MeetingAtleti.CodiceAtletaOld = [MeetingAtletiImp]![CodiceAtleta]
WHERE
  (
    (
      (QryAtletiDoppiGen.CodiceAtleta) Is Null
    )
  );
