INSERT INTO SocietaPerLocalita (CodSocietà, IdLocalità)
SELECT
  MeetingAtleti.CodSocietà,
  MeetingIscrizioni.IdLocalità
FROM
  (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  INNER JOIN Località ON MeetingIscrizioni.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (Località.TipoCampionato) = 1
    )
    AND (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "A"
    )
  )
GROUP BY
  MeetingAtleti.CodSocietà,
  MeetingIscrizioni.IdLocalità;
