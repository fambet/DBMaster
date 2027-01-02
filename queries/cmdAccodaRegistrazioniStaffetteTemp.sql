INSERT INTO RegistrazioniStaffetteTemp (Registrazione, IdgaraLocalità)
SELECT
  [Staffette].[Registrazione],
  [GareLocalità].[IdgaraLocalità]
FROM
  (
    ImportaIscrizioni
    INNER JOIN GareLocalità ON (
      [ImportaIscrizioni].[Categoria] = [GareLocalità].[Categoria]
    )
    AND (
      [ImportaIscrizioni].[Sesso] = [GareLocalità].[Sesso]
    )
    AND (
      [ImportaIscrizioni].[Gara] = [GareLocalità].[IdGara]
    )
  )
  INNER JOIN Staffette ON [GareLocalità].[IdgaraLocalità] = [Staffette].[IdGaraLocalità]
WHERE
  (
    (
      ([GareLocalità].[IdLocalità]) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    And (
      (
        [ImportaIscrizioni].[Staffetta]
      ) = True
    )
    And (
      ([Staffette].[CodSocietà]) = [forms]![Importaiscrizioni]![CodSocietaNew]
    )
    And (
      ([Staffette].[EsitoGara]) = 2
      Or (([Staffette].[EsitoGara]) = 3 And ([Staffette].[CodiceSqualifica]) = 9)
    )
  );
