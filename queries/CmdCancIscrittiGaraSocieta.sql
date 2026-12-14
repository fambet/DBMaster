DELETE MeetingIscritti.*,
MeetingIscritti.IdLocalità
FROM
  (
    SelezioneCodSocietaTemp
    INNER JOIN MeetingAtleti ON SelezioneCodSocietaTemp.CodSocieta = MeetingAtleti.CodSocietà
  )
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = forms!ImpostaLocalitàmeeting!CercaLocalità
    )
  );
