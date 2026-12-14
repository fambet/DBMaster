UPDATE
  (
    MeetingIscrizioni
    INNER JOIN SessoGaraPfin ON MeetingIscrizioni.IdGaraLocalità = SessoGaraPfin.IdGaraLocalità
  )
  INNER JOIN MeetingAtleti ON (
    MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  AND (
    MeetingAtleti.Sesso = SessoGaraPfin.Sesso
  )
  AND (
    MeetingAtleti.TipoAtleta = SessoGaraPfin.TipoAtleta
  )
SET
  MeetingIscrizioni.SessoGaraPFin = [SessoGaraPFin]![SessoGaraPFin]
WHERE
  (
    (
      (
        MeetingIscrizioni.SessoGaraPFin
      ) Is Null
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
