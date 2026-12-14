UPDATE
  RicevuteT2
  INNER JOIN Ricevute ON (
    RicevuteT2.Idlocalità = Ricevute.Idlocalità
  )
  AND (
    RicevuteT2.CodSocietà = Ricevute.CodSocietà
  )
  AND (
    RicevuteT2.Staffetta = Ricevute.Staffetta
  )
  AND (
    RicevuteT2.DescIscrizione = Ricevute.DescIscrizione
  )
SET
  Ricevute.DescIscrizione = [RicevuteT2]![DescIscrizione],
  Ricevute.Numero = [RicevuteT2]![Numero],
  Ricevute.QuotaPerGara = [RicevuteT2]![QuotaPerGara],
  Ricevute.ImportoTot = [RicevuteT2]![ImportoTot];
