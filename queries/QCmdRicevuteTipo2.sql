INSERT INTO Ricevute (
  Idlocalità, DescLocalità, CodSocietà,
  Società, Staffetta, DescIscrizione,
  Numero, QuotaPerGara, ImportoTot,
  Progressivo, DescRicevuta
)
SELECT
  RicevuteT2.Idlocalità,
  RicevuteT2.DescLocalità,
  RicevuteT2.CodSocietà,
  RicevuteT2.Società,
  RicevuteT2.Staffetta,
  RicevuteT2.DescIscrizione,
  RicevuteT2.Numero,
  RicevuteT2.QuotaPerGara,
  RicevuteT2.ImportoTot,
  RicevuteT2.Progressivo,
  RicevuteT2.DescRicevuta
FROM
  RicevuteT2
  LEFT JOIN Ricevute ON (
    RicevuteT2.Staffetta = Ricevute.Staffetta
  )
  AND (
    RicevuteT2.CodSocietà = Ricevute.CodSocietà
  )
  AND (
    RicevuteT2.Idlocalità = Ricevute.Idlocalità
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
