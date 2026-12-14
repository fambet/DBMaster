SELECT DISTINCT
  Errori_Impiscrizioni.Atleta,
  Errori_Impiscrizioni.Sesso,
  Errori_Impiscrizioni.Anno,
  Errori_Impiscrizioni.Gara,
  Errori_Impiscrizioni.CodSocietà,
  Errori_Impiscrizioni.Società,
  Distanze.Staffetta
FROM
  Errori_Impiscrizioni
  LEFT JOIN Distanze ON Errori_Impiscrizioni.Gara = Distanze.Gara
WHERE
  (
    (
      (Errori_Impiscrizioni.Errore) = "Gara scartata"
    )
  );
