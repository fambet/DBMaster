DELETE MeetingIscritti.*,
ClSocietaAggiuntivaAgonisti.CodSocietà,
MeetingAtleti.TipoAtleta
FROM
  (
    Società
    INNER JOIN (
      MeetingAtleti
      INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  LEFT JOIN ClSocietaAggiuntivaAgonisti ON Società.CodSocietà = ClSocietaAggiuntivaAgonisti.CodSocietà
WHERE
  (
    (
      (
        ClSocietaAggiuntivaAgonisti.CodSocietà
      ) Is Null
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "A"
    )
  );
