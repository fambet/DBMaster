INSERT INTO Coefficienti (
  IdgaraLocalità, Categoria, Sesso,
  Numero, Coefficiente, Coefficiente2
)
SELECT
  Combinata.IdCombinata,
  Categorie.Categoria,
  MeetingAtleti.Sesso,
  Count(MeetingAtleti.CodiceAtleta) AS Numero,
  Int(
    [Numero] / [Forms]![LocalitàDati]![DivisoreCoefficiente]
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente] + 1 AS Coefficiente,
  Int(
    [Numero] / [Forms]![LocalitàDati]![DivisoreCoefficiente2]
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente2] + 1 AS Coefficiente2
FROM
  (
    Categorie
    INNER JOIN MeetingAtleti ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
  )
  INNER JOIN (
    Località
    INNER JOIN Combinata ON Località.IdLocalità = Combinata.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![impostalocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Combinata.IdCombinata,
  Categorie.Categoria,
  MeetingAtleti.Sesso;
