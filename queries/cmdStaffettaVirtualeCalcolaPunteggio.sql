UPDATE
  StaffettaVirtualeClassifica
  INNER JOIN Punteggi ON StaffettaVirtualeClassifica.Posizione = Punteggi.Graduatoria
SET
  StaffettaVirtualeClassifica.Punteggio = [Punteggi]![Punteggio2]
WHERE
  (
    (
      (Punteggi.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (
        StaffettaVirtualeClassifica.TipoAtleta
      ) = "A"
    )
  );
