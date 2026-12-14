INSERT INTO MeetingIscrizioni (
  IdGaraLocalità, CodiceAtleta, IdLocalità,
  Min, Sec, Cent, TempoIscrizione, PiazzAss
)
SELECT
  MeetingIscrizioni.IdGaraDest,
  MeetingIscrizioni.CodiceAtleta,
  GareLocalità.IdLocalità,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  Format([minG], "00")& "." & Format([SecG], "00")& "." & Format([Centg], "00") AS TempoIscrizione,
  MeetingIscrizioni.PiazzAss
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.IdGaraDest) Is Not Null
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Livello) = "b"
      Or (GareLocalità.Livello) = "d"
    )
    AND (
      (MeetingIscrizioni.PiazzAss) <= 8
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
