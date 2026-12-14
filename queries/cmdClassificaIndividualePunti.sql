INSERT INTO ClassificaIndividuale (
  CodiceAtleta, Atleta, Societa, Sesso,
  AnnoNascita, Categoria, Punti, Ori,
  Piazzamento, TotaleGareValide
)
SELECT
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Atleta,
  Società.Società,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Sesso,
  MeetingAtleti.AnnoNascita,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Categoria,
  Sum(
    ClassificaIndividuale_MiglioriPunteggi_Finale.Punteggio
  ) AS Punti,
  Nz(
    [qrymiglioripunteggiori]![Ori],
    0
  ) AS Ori,
  0 AS Piazzamento,
  qryClassificaIndividuale_TotaleGare.NumTotaleGare
FROM
  Società
  INNER JOIN (
    (
      (
        MeetingAtleti
        INNER JOIN ClassificaIndividuale_MiglioriPunteggi_Finale ON MeetingAtleti.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
      )
      LEFT JOIN QryMiglioriPunteggiOri ON ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta = QryMiglioriPunteggiOri.CodiceAtleta
    )
    INNER JOIN qryClassificaIndividuale_TotaleGare ON ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta = qryClassificaIndividuale_TotaleGare.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
GROUP BY
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Atleta,
  Società.Società,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Sesso,
  MeetingAtleti.AnnoNascita,
  ClassificaIndividuale_MiglioriPunteggi_Finale.Categoria,
  Nz(
    [qrymiglioripunteggiori]![Ori],
    0
  ),
  0,
  qryClassificaIndividuale_TotaleGare.NumTotaleGare;
