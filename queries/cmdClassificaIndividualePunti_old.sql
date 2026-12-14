INSERT INTO ClassificaIndividuale (
  CodiceAtleta, Atleta, Societa, Sesso,
  AnnoNascita, Categoria, Punti, Ori,
  Piazzamento
)
SELECT
  ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta,
  ClassificaIndividuale_MiglioriPunteggi.Atleta,
  Società.Società,
  ClassificaIndividuale_MiglioriPunteggi.Sesso,
  MeetingAtleti.AnnoNascita,
  ClassificaIndividuale_MiglioriPunteggi.Categoria,
  Sum(
    ClassificaIndividuale_MiglioriPunteggi.Punteggio
  ) AS Punti,
  nz(
    [qrymiglioripunteggiori]![Ori],
    0
  ) AS Ori,
  0 AS Piazzamento
FROM
  Società
  INNER JOIN (
    (
      ClassificaIndividuale_MiglioriPunteggi
      LEFT JOIN QryMiglioriPunteggiOri ON ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta = QryMiglioriPunteggiOri.CodiceAtleta
    )
    INNER JOIN MeetingAtleti ON ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta = MeetingAtleti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
GROUP BY
  ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta,
  ClassificaIndividuale_MiglioriPunteggi.Atleta,
  Società.Società,
  ClassificaIndividuale_MiglioriPunteggi.Sesso,
  MeetingAtleti.AnnoNascita,
  ClassificaIndividuale_MiglioriPunteggi.Categoria,
  nz(
    [qrymiglioripunteggiori]![Ori],
    0
  ),
  0;
