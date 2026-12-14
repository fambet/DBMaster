SELECT
  Max(
    MeetingIscrizioni.Registrazione
  ) AS UltimaReg
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
