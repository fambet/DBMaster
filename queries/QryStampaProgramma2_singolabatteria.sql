SELECT
  QryStampaProgramma2_Batterie.CodiceAtleta,
  QryStampaProgramma2_Batterie.Atleta,
  QryStampaProgramma2_Batterie.Vasca,
  QryStampaProgramma2_Batterie.Categoria,
  QryStampaProgramma2_Batterie.DescCategoria,
  QryStampaProgramma2_Batterie.Sesso,
  QryStampaProgramma2_Batterie.DescSesso,
  QryStampaProgramma2_Batterie.Società,
  QryStampaProgramma2_Batterie.DescGara,
  QryStampaProgramma2_Batterie.Turno,
  QryStampaProgramma2_Batterie.GaraNum,
  QryStampaProgramma2_Batterie.AnnoNascita,
  QryStampaProgramma2_Batterie.DescLocalità,
  QryStampaProgramma2_Batterie.Località,
  QryStampaProgramma2_Batterie.TempoIscrizioneTxt,
  QryStampaProgramma2_Batterie.GaraTxtProgramma,
  QryStampaProgramma2_Batterie.GaraTurno,
  QryStampaProgramma2_Batterie.SerieCrono,
  QryStampaProgramma2_Batterie.Corsia,
  " CRONO " & [SerieCrono] AS DescBatteria
FROM
  QryStampaProgramma2_Batterie
WHERE
  (
    (
      (
        QryStampaProgramma2_Batterie.Turno
      ) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
    AND (
      (
        QryStampaProgramma2_Batterie.SerieCrono
      ) = [forms]![RisultatiConRegistrazione]![Batteria]
    )
  )
ORDER BY
  QryStampaProgramma2_Batterie.Turno,
  QryStampaProgramma2_Batterie.GaraNum,
  QryStampaProgramma2_Batterie.SerieCrono,
  QryStampaProgramma2_Batterie.Corsia;
