SELECT
  MeetingIscrizioni.CodiceAtleta,
  Count(
    MeetingIscrizioni.IdGaraLocalità
  ) AS ConteggioDiIdGaraLocalità
FROM
  MeetingIscrizioni
  INNER JOIN Località ON MeetingIscrizioni.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (Località.TipoCampionato) = [Forms]![ClassificheStagionali]![TipoCampionato]
    )
    AND (
      (MeetingIscrizioni.IdGara) Not Like "25*"
    )
  )
GROUP BY
  MeetingIscrizioni.CodiceAtleta
HAVING
  (
    (
      (MeetingIscrizioni.CodiceAtleta) In (
        SELECT
          ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
        FROM
          ClassificaIndividuale_MiglioriPunteggi_Finale
        GROUP BY
          ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
      )
    )
    AND (
      (
        Count(
          MeetingIscrizioni.IdGaraLocalità
        )
      ) >= [Forms]![ClassificheStagionali]![FiltroNumGare]
    )
  );
