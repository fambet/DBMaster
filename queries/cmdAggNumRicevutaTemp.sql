UPDATE
  NumRicevutaTemp
  INNER JOIN Ricevute ON (
    NumRicevutaTemp.CodSocieta = Ricevute.CodSocietà
  )
  AND (
    NumRicevutaTemp.Idlocalità = Ricevute.Idlocalità
  )
SET
  Ricevute.Progressivo = [NumRicevutaTemp]![NumRicevuta];
