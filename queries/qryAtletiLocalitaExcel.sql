SELECT
  [Località] & " - " & [dataManifestazione] AS DescLocalità,
  QryMeetingAtleti.Società,
  QryMeetingAtleti.CodFiscaleSoc AS [CodFiscale Societa],
  QryMeetingAtleti.Atleta,
  QryMeetingAtleti.Sesso,
  QryMeetingAtleti.AnnoNascita AS Anno,
  QryMeetingAtleti.DescCategoria AS Categoria,
  QryMeetingAtleti.CodFiscale AS [CodFiscale Atleta],
  QryMeetingAtleti.Regione
FROM
  Località
  INNER JOIN (
    MeetingIscritti
    INNER JOIN QryMeetingAtleti ON MeetingIscritti.CodiceAtleta = QryMeetingAtleti.CodiceAtleta
  ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
GROUP BY
  [Località] & " - " & [dataManifestazione],
  QryMeetingAtleti.Società,
  QryMeetingAtleti.CodFiscaleSoc,
  QryMeetingAtleti.Atleta,
  QryMeetingAtleti.Sesso,
  QryMeetingAtleti.AnnoNascita,
  QryMeetingAtleti.DescCategoria,
  QryMeetingAtleti.CodFiscale,
  QryMeetingAtleti.Regione,
  Località.IdLocalità,
  IIf(
    [Forms]![ElencoAtleti]![OrdineSesso] = -1,
    [QryMeetingAtleti]![Sesso], 0
  ),
  IIf(
    [Forms]![ElencoAtleti]![OrdineAnno] = -1,
    [QryMeetingAtleti]![AnnoNascita],
    0
  ),
  IIf(
    [Forms]![ElencoAtleti]![OrdineAtleta] = -1,
    [QryMeetingAtleti]![Atleta], 0
  )
HAVING
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  IIf(
    [Forms]![ElencoAtleti]![OrdineSesso] = -1,
    [QryMeetingAtleti]![Sesso], 0
  ),
  IIf(
    [Forms]![ElencoAtleti]![OrdineAnno] = -1,
    [QryMeetingAtleti]![AnnoNascita],
    0
  ),
  IIf(
    [Forms]![ElencoAtleti]![OrdineAtleta] = -1,
    [QryMeetingAtleti]![Atleta], 0
  );
