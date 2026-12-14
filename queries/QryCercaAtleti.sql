SELECT
  QryRisultati.Registrazione AS Atleta,
  QryRisultati.Registrazione,
  QryRisultati.IdGara
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdgaraLocalità) = IIf(
        [Forms]![RisultatiConRegistrazione]![SelezioneGara] > 0,
        [Forms]![RisultatiConRegistrazione]![SelezioneGara],
        [IdGaraLocalità]
      )
    )
    AND (
      (QryRisultati.Turno) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
  );
UNION
SELECT
  QryRisultati.Atleta,
  QryRisultati.Registrazione,
  QryRisultati.IdGara
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdgaraLocalità) = IIf(
        [Forms]![RisultatiConRegistrazione]![SelezioneGara] > 0,
        [Forms]![RisultatiConRegistrazione]![SelezioneGara],
        [IdGaraLocalità]
      )
    )
    AND (
      (QryRisultati.Turno) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
  );
