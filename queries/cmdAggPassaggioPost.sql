UPDATE
  GareLocalità
  INNER JOIN (
    Passaggi
    INNER JOIN PassaggiCollegati ON (
      Passaggi.IdGaraLocalità = PassaggiCollegati.IdGaraLocalità
    )
    AND (
      Passaggi.CodiceAtleta = PassaggiCollegati.CodiceAtleta
    )
    AND (
      Passaggi.NumPassaggio = PassaggiCollegati.NumPassaggio
    )
  ) ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
SET
  Passaggi.PassaggioPost = [PassaggiCollegati]![PassaggioPost]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
