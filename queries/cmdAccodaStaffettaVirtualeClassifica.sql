INSERT INTO StaffettaVirtualeClassifica (
  TipoAtleta, Sesso, Categoria, CodSocietà,
  PuntiTabellari
)
SELECT
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.Categoria,
  StaffettaVirtualePuntiTab.CodSocietà,
  Sum(
    StaffettaVirtualePuntiTab.PuntiTab
  ) AS PuntiTabellari
FROM
  StaffettaVirtualePuntiTab
GROUP BY
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.Categoria,
  StaffettaVirtualePuntiTab.CodSocietà
ORDER BY
  StaffettaVirtualePuntiTab.TipoAtleta,
  StaffettaVirtualePuntiTab.Sesso,
  StaffettaVirtualePuntiTab.Categoria,
  Sum(
    StaffettaVirtualePuntiTab.PuntiTab
  ) DESC;
