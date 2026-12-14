SELECT
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.CodSocietà,
  Count(
    StaffettaVirtualePuntiTab.CodiceAtleta
  ) AS NumPunteggi
FROM
  StaffettaVirtualePuntiTab
GROUP BY
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.CodSocietà
HAVING
  (
    (
      (
        StaffettaVirtualePuntiTab.TipoAtleta
      ) = "M"
    )
  );
