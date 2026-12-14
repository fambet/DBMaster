SELECT
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  [QrymeetingAtleti]![Atleta] & "(" & [QrymeetingAtleti]![Datanascita] & ")" AS Atletatxt,
  QryMeetingAtleti.CodFiscale,
  QryMeetingAtleti.Sesso,
  QryMeetingAtleti.AnnoNascita,
  QryMeetingAtleti.DescCategoria,
  QryMeetingAtleti.Società,
  QryMeetingAtleti.Regione,
  QryMeetingAtleti.GruppoCategoria
FROM
  Località
  INNER JOIN (
    MeetingIscritti
    INNER JOIN QryMeetingAtleti ON MeetingIscritti.CodiceAtleta = QryMeetingAtleti.CodiceAtleta
  ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
