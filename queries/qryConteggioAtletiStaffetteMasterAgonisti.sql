SELECT
  qryConteggioAtletiMasterAgonisti.Società,
  qryConteggioAtletiMasterAgonisti.Agonisti AS Atleti_Agonisti,
  qryConteggioAtletiMasterAgonisti.Master AS Atleti_Master,
  qryConteggioAtletiMasterAgonisti.TotaleAtleti,
  CInt(
    nz(
      [qryConteggioStaffetteMasterAgonisti]![Agonisti],
      0
    )
  ) AS Staff_Agonisti,
  CInt(
    nz(
      [qryConteggioStaffetteMasterAgonisti]![Master],
      0
    )
  ) AS Staff_Master,
  CInt(
    nz([TotStaffette], 0)
  ) AS Tot_Staff
FROM
  qryConteggioAtletiMasterAgonisti
  LEFT JOIN qryConteggioStaffetteMasterAgonisti ON qryConteggioAtletiMasterAgonisti.Società = qryConteggioStaffetteMasterAgonisti.Denominazione
ORDER BY
  qryConteggioAtletiMasterAgonisti.Società;
