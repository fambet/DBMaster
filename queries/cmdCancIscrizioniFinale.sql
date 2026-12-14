DELETE MeetingIscrizioni.*,
GareLocalità.IdLocalità,
GareLocalità.Livello
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Livello) = "f"
    )
  );
