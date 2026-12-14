SELECT
  QryStampaProgramma_percartellini.CodiceAtletaProgramma AS CodiceAtleta,
  QryStampaProgramma_percartellini.Atleta,
  QryStampaProgramma_percartellini.Vasca AS IdVasca,
  QryStampaProgramma_percartellini.Vasca,
  QryStampaProgramma_percartellini.Categoria,
  QryStampaProgramma_percartellini.DescCategoria,
  QryStampaProgramma_percartellini.Sesso,
  QryStampaProgramma_percartellini.DescSesso,
  QryStampaProgramma_percartellini.Società,
  QryStampaProgramma_percartellini.DescGara,
  QryStampaProgramma_percartellini.Turno,
  QryStampaProgramma_percartellini.GaraNum,
  QryStampaProgramma_percartellini.AnnoNascita,
  QryStampaProgramma_percartellini.DescLocalità,
  QryStampaProgramma_percartellini.Località,
  QryStampaProgramma_percartellini.TempoIscrizioneTxt,
  QryStampaProgramma_percartellini.GaraTxtProgrammaEng,
  QryStampaProgramma_percartellini.GaraTurno,
  QryStampaProgramma_percartellini.SerieCrono,
  QryStampaProgramma_percartellini.Corsia,
  " CRONO " & [SerieCrono] AS DescBatteria
FROM
  QryStampaProgramma_percartellini
WHERE
  (
    (
      (
        QryStampaProgramma_percartellini.Turno
      ) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
    AND (
      (
        QryStampaProgramma_percartellini.SerieCrono
      ) = [forms]![RisultatiConRegistrazione]![Batteria]
    )
  )
ORDER BY
  QryStampaProgramma_percartellini.Turno,
  QryStampaProgramma_percartellini.GaraNum,
  QryStampaProgramma_percartellini.SerieCrono,
  QryStampaProgramma_percartellini.Corsia;
