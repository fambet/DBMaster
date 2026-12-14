SELECT
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.CodSocietà,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.Categoria,
  Count(
    StaffettaVirtualePuntiTab.CodiceAtleta
  ) AS NumPunteggi
FROM
  StaffettaVirtualePuntiTab
GROUP BY
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.CodSocietà,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.Categoria;
