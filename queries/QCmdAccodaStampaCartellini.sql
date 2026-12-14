INSERT INTO StampaCartelliniSelGara (IdGaraLocalità)
SELECT
  [GareLocalità].[IdgaraLocalità]
FROM
  GareLocalità
WHERE
  (
    (
      ([GareLocalità].[IdLocalità]) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
