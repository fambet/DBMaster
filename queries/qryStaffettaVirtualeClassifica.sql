SELECT
  StaffettaVirtualeClassifica.TipoAtleta,
  StaffettaVirtualeClassifica.Sesso,
  StaffettaVirtualeClassifica.Categoria,
  StaffettaVirtualeClassifica.PuntiTabellari,
  StaffettaVirtualeClassifica.Posizione,
  StaffettaVirtualeClassifica.CodSocietà,
  Società.Società,
  Società.Regione,
  StaffettaVirtualeClassifica.Punteggio,
  StaffettaVirtualeClassifica.DescStaffetta
FROM
  StaffettaVirtualeClassifica
  INNER JOIN Società ON StaffettaVirtualeClassifica.CodSocietà = Società.CodSocietà
ORDER BY
  StaffettaVirtualeClassifica.TipoAtleta,
  StaffettaVirtualeClassifica.Sesso,
  StaffettaVirtualeClassifica.Categoria,
  StaffettaVirtualeClassifica.PuntiTabellari DESC,
  StaffettaVirtualeClassifica.Posizione;
