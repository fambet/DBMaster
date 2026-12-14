SELECT DISTINCTROW
  qryUSocietaTurno.IdLocalità,
  qryUSocietaTurno.DescLocalità,
  qryUSocietaTurno.Turno,
  qryUSocietaTurno.Regione,
  qryUSocietaTurno.Denominazione,
  qryUSocietaTurno.CodiceSocietà,
  Max(
    IIf(
      [AtletiFemmine]![NumAtleti] Is Null,
      0, [AtletiFemmine]![NumAtleti]
    )
  ) AS NrF,
  Max(
    IIf(
      [AtletiMaschi]![NumAtleti] Is Null,
      0, [AtletiMaschi]![NumAtleti]
    )
  ) AS NrM,
  [Nrm] + [Nrf] AS Tot,
  Max(
    IIf(
      [GareUomini]![NumGare] Is Null, 0,
      [GareUomini]![NumGare]
    )
  ) AS PrGrM,
  Max(
    IIf(
      [GareDonne]![NumGare] Is Null, 0, [GareDonne]![NumGare]
    )
  ) AS PrGrF,
  [PrGrM] + [PrGrF] AS TotPG,
  Max(
    IIf(
      [StaffetteF]![NumGare] Is Null, 0,
      [StaffetteF]![NumGare]
    )
  ) AS StaffF,
  Max(
    IIf(
      [StaffetteM]![NumGare] Is Null, 0,
      [StaffetteM]![NumGare]
    )
  ) AS StaffM,
  Max(
    IIf(
      [StaffetteZ]![NumGare] Is Null, 0,
      [StaffetteZ]![NumGare]
    )
  ) AS StaffZ,
  [StaffF] + [StaffM] + [Staffz] AS Staff
FROM
  (
    (
      (
        (
          (
            (
              qryUSocietaTurno
              LEFT JOIN AtletiMaschi ON (
                qryUSocietaTurno.Turno = AtletiMaschi.Turno
              )
              AND (
                qryUSocietaTurno.CodiceSocietà = AtletiMaschi.CodSocietà
              )
            )
            LEFT JOIN GareUomini ON (
              qryUSocietaTurno.Turno = GareUomini.Turno
            )
            AND (
              qryUSocietaTurno.CodiceSocietà = GareUomini.CodSocietà
            )
          )
          LEFT JOIN AtletiFemmine ON (
            qryUSocietaTurno.Turno = AtletiFemmine.Turno
          )
          AND (
            qryUSocietaTurno.CodiceSocietà = AtletiFemmine.CodSocietà
          )
        )
        LEFT JOIN StaffetteF ON (
          qryUSocietaTurno.Turno = StaffetteF.Turno
        )
        AND (
          qryUSocietaTurno.CodiceSocietà = StaffetteF.CodSocietà
        )
      )
      LEFT JOIN StaffetteM ON (
        qryUSocietaTurno.Turno = StaffetteM.Turno
      )
      AND (
        qryUSocietaTurno.CodiceSocietà = StaffetteM.CodSocietà
      )
    )
    LEFT JOIN GareDonne ON (
      qryUSocietaTurno.Turno = GareDonne.Turno
    )
    AND (
      qryUSocietaTurno.CodiceSocietà = GareDonne.CodSocietà
    )
  )
  LEFT JOIN StaffetteZ ON (
    qryUSocietaTurno.Turno = StaffetteZ.Turno
  )
  AND (
    qryUSocietaTurno.CodiceSocietà = StaffetteZ.CodSocietà
  )
GROUP BY
  qryUSocietaTurno.IdLocalità,
  qryUSocietaTurno.DescLocalità,
  qryUSocietaTurno.Turno,
  qryUSocietaTurno.Regione,
  qryUSocietaTurno.Denominazione,
  qryUSocietaTurno.CodiceSocietà;
