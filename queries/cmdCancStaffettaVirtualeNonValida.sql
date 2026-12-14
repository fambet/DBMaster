DELETE StaffettaVirtualePuntiTab.*
FROM
  StaffettaVirtualePuntiTab
  INNER JOIN staffettaVirtualeNonValide ON (
    StaffettaVirtualePuntiTab.CodSocietà = staffettaVirtualeNonValide.CodSocietà
  )
  AND (
    StaffettaVirtualePuntiTab.Categoria = staffettaVirtualeNonValide.Categoria
  )
  AND (
    StaffettaVirtualePuntiTab.Sesso = staffettaVirtualeNonValide.Sesso
  );
