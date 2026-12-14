UPDATE
  StaffettaVirtualeClassifica
SET
  StaffettaVirtualeClassifica.DescStaffetta = ConcatRelated(
    "DescRiga", "", "", "StaffettaVirtualePuntiTab",
    "categoria = """ & [categoria] & """ and CodSocietà = """ & [CodSocietà] & """ and Sesso = """ & [sesso] & """"
  );
