UPDATE
  Combinata
  INNER JOIN (
    (
      (
        MeetingAtleti
        INNER JOIN Categorie ON MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      INNER JOIN TempoBase ON (
        Categorie.Categoria = TempoBase.IdCategoria
      )
      AND (
        MeetingAtleti.Sesso = TempoBase.Sesso
      )
    )
    INNER JOIN DescIdCombinata ON (
      TempoBase.Gara = DescIdCombinata.IdGaraPunteggio
    )
    AND (
      TempoBase.IdVasca = DescIdCombinata.IdVascaPunteggio
    )
  ) ON (
    Combinata.IdCombinata = DescIdCombinata.IdCombinata
  )
  AND (
    MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
  )
SET
  Combinata.PunteggioCombinata = Round(
    [TempoBase] / [tempocombinata] * 1000,
    2
  )
WHERE
  (
    (
      (Combinata.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
