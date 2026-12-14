UPDATE
  RicevuteT1
  INNER JOIN Ricevute ON (
    RicevuteT1.Staffetta = Ricevute.Staffetta
  )
  AND (
    RicevuteT1.CodSocietà = Ricevute.CodSocietà
  )
  AND (
    RicevuteT1.Idlocalità = Ricevute.Idlocalità
  )
SET
  Ricevute.DescIscrizione = [RicevuteT1]![DescIscrizione],
  Ricevute.Numero = [RicevuteT1]![Numero],
  Ricevute.QuotaPerGara = [RicevuteT1]![QuotaPerGara],
  Ricevute.ImportoTot = [RicevuteT1]![ImportoTot];
