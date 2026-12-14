SELECT
  SocietàImp.Società,
  SocietàImp.SocietàNew,
  SocietàImp.Aggiungere
FROM
  SocietàImp
WHERE
  (
    (
      (SocietàImp.Aggiungere) = Yes
    )
    AND (
      (SocietàImp.CodSocietà) <> DLookUp("Fittizio", "Parametri")
    )
  );
