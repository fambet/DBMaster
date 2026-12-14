SELECT
  Società.Società,
  SocietàImp.Società AS Società_Da_Imp,
  SocietàImp.Aggiungere
FROM
  Società
  INNER JOIN SocietàImp ON Società.CodSocietà = SocietàImp.CodSocietà
WHERE
  (
    (
      (Società.Società) <> SocietàImp!Società
    )
  );
