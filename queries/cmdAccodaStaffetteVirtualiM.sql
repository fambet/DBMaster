INSERT INTO StaffettaVirtualePuntiTab (
  PuntiTab, TipoAtleta, CodSocietà,
  Sesso, Categoria, CodiceAtleta, IdGara,
  IdGaraLocalità, Tempo, DescRiga
)
SELECT
  StaffettaVirtualePuntiTabTempM.PuntiTab,
  StaffettaVirtualePuntiTabTempM.TipoAtleta,
  StaffettaVirtualePuntiTabTempM.CodSocietà,
  "Z" AS Sesso,
  "Master" AS Categoria,
  StaffettaVirtualePuntiTabTempM.CodiceAtleta,
  StaffettaVirtualePuntiTabTempM.IdGara,
  StaffettaVirtualePuntiTabTempM.IdGaraLocalità,
  StaffettaVirtualePuntiTabTempM.Tempo,
  StaffettaVirtualePuntiTabTempM.DescRiga
FROM
  StaffettaVirtualePuntiTabTempM
WHERE
  (
    (
      (
        StaffettaVirtualePuntiTabTempM.TipoAtleta
      ) = "M"
    )
  );
