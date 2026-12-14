SELECT
  Località.DataManifestazione AS DataI,
  Format([Località], ">") AS LocalitàTxt,
  Combinata.IdCombinata AS IdGaralocalità,
  "Combinata" AS Gara,
  DescIdCombinata.DescIdCombinata AS DescGara,
  Combinata.ClCombinata AS Piazzamento,
  Combinata.CodiceAtleta,
  Left(
    Format([Atleta], ">"),
    25
  ) AS AtletaTxt,
  MeetingAtleti.AnnoNascita,
  Format([Sesso], ">") AS SessoTxt,
  DescCategorie.Categoria,
  DescCategorie.DescCategoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  Format(
    Int(
      [Combinata]![TempoCombinata] / 60
    ),
    "00"
  )& " " & Format(
    Int(
      [Combinata]![TempoCombinata] Mod 60
    ),
    "00"
  )& " " & Format(
    (
      [Combinata]![TempoCombinata] - Int([Combinata]![TempoCombinata])
    ) * 100,
    "00"
  ) AS TempoGaraTxt,
  Combinata.TempoCombinata AS TempoGara,
  "" AS GaraAustraliana,
  Combinata.PunteggioCombinata AS Punteggio,
  IIf(
    [Punteggio] > 0,
    Format([Punteggio], "Fixed"),
    ""
  ) AS PunteggioTxt,
  0 AS Punti_Tabellari,
  "" AS Atleta1,
  "" AS TempoFrazione1,
  False AS Staffetta,
  Società.Regione,
  "" AS DescPrimatoTxt,
  "" AS PrimatoCat
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        DescCategorie
        INNER JOIN (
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
        ) ON DescCategorie.Categoria = Categorie.Categoria
      )
      INNER JOIN (
        Località
        INNER JOIN (
          Combinata
          INNER JOIN DescIdCombinata ON (
            Combinata.IdLocalità = DescIdCombinata.IdLocalità
          )
          AND (
            Combinata.IdCombinata = DescIdCombinata.IdCombinata
          )
        ) ON Località.IdLocalità = Combinata.IdLocalità
      ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
    ) ON (
      MeetingIscritti.IdLocalità = Combinata.IdLocalità
    )
    AND (
      MeetingIscritti.CodiceAtleta = Combinata.CodiceAtleta
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Combinata.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
