UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Punteggio = [PunteggioImp]
WHERE
  (
    (
      (Staffette.CategoriaStaffetta) = [CategoriaImp]
    )
    AND (
      (Staffette.Sesso) = [SessoImp]
    )
    AND (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (Staffette.Piazzamento) = [PiazzamentoImp]
    )
  );
