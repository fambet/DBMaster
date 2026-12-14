UPDATE
  (
    Località
    INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
  )
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = 0
WHERE
  (
    (
      (MeetingIscrizioni.Piazzamento) > [Località]![LimiteGareClMSocieta]
    )
    AND (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
