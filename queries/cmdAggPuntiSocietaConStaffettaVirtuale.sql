UPDATE
  ClassificaSocietà
  INNER JOIN StaffettaVirtuale_PunteggioSocieta ON ClassificaSocietà.CodSocietà = StaffettaVirtuale_PunteggioSocieta.CodSocietà
SET
  ClassificaSocietà.Punteggio = [ClassificaSocietà]![Punteggio] + [StaffettaVirtuale_PunteggioSocieta]![PuntiSocietaStaffettaVirtuale]
WHERE
  (
    (
      (
        StaffettaVirtuale_PunteggioSocieta.PuntiSocietaStaffettaVirtuale
      ) Is Not Null
    )
  );
