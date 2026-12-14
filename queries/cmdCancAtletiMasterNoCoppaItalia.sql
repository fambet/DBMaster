DELETE MeetingIscritti.*,
ClSocietaAggiuntivaMaster.CodSocietà,
MeetingAtleti.TipoAtleta
FROM
  (
    Società
    LEFT JOIN ClSocietaAggiuntivaMaster ON Società.CodSocietà = ClSocietaAggiuntivaMaster.CodSocietà
  )
  INNER JOIN (
    MeetingAtleti
    INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (
        ClSocietaAggiuntivaMaster.CodSocietà
      ) Is Null
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
  );
