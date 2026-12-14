INSERT INTO Ricevute (
  Idlocalità, DescLocalità, CodSocietà,
  Società, Staffetta, DescIscrizione,
  Numero, QuotaPerGara, ImportoTot,
  Progressivo, DescRicevuta
)
SELECT
  RicevuteT1.Idlocalità,
  RicevuteT1.DescLocalità,
  RicevuteT1.CodSocietà,
  RicevuteT1.Società,
  RicevuteT1.Staffetta,
  RicevuteT1.DescIscrizione,
  RicevuteT1.Numero,
  RicevuteT1.QuotaPerGara,
  RicevuteT1.ImportoTot,
  RicevuteT1.Progressivo,
  Ricevute.DescRicevuta
FROM
  RicevuteT1
  LEFT JOIN Ricevute ON (
    RicevuteT1.Staffetta = Ricevute.Staffetta
  )
  AND (
    RicevuteT1.CodSocietà = Ricevute.CodSocietà
  )
  AND (
    RicevuteT1.Idlocalità = Ricevute.Idlocalità
  )
WHERE
  (
    (
      (Ricevute.Idlocalità) Is Null
    )
    AND (
      (Ricevute.CodSocietà) Is Null
    )
    AND (
      (Ricevute.Staffetta) Is Null
    )
  );
