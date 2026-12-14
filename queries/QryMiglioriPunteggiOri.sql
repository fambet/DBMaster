SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  Count(
    MeetingIscrizioni.IdGaraLocalità
  ) AS Ori
FROM
  (
    MeetingAtleti
    INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  INNER JOIN Località ON MeetingIscrizioni.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (Località.TipoCampionato) = [Forms]![ClassificheStagionali]![TipoCampionato]
    )
    AND (
      (MeetingIscrizioni.IdGara) Not Like "25*"
    )
  )
GROUP BY
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingIscrizioni.Piazzamento
HAVING
  (
    (
      (MeetingIscrizioni.Piazzamento) = 1
    )
  );
