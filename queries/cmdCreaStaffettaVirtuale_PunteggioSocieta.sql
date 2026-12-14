SELECT
  StaffettaVirtualeClassifica.CodSocietà,
  Sum(
    StaffettaVirtualeClassifica.Punteggio
  ) AS PuntiSocietaStaffettaVirtuale INTO StaffettaVirtuale_PunteggioSocieta
FROM
  StaffettaVirtualeClassifica
WHERE
  (
    (
      (
        StaffettaVirtualeClassifica.TipoAtleta
      ) = "A"
    )
  )
GROUP BY
  StaffettaVirtualeClassifica.CodSocietà;
