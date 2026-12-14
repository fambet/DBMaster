UPDATE
  (
    MeetingAtleti
    INNER JOIN Categorie ON (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
    )
  )
  INNER JOIN Combinata ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
SET
  Combinata.PunteggioCombinata = [PunteggioImp]
WHERE
  (
    (
      (Combinata.ClCombinata) >= [PiazzamentoImp]
    )
    AND (
      (Categorie.Categoria) Is Not Null
    )
    AND (
      (Combinata.IdLocalità) = [IdLocalitaImp]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = [TipoAtletaImp]
    )
  );
