INSERT INTO Coefficienti (
  IdgaraLocalità, IdGara, Categoria,
  Sesso, Numero, Coefficiente, Coefficiente2
)
SELECT
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Categorie.Categoria,
  GareLocalità.Sesso,
  Count(MeetingAtleti.CodiceAtleta) AS Numero,
  Int(
    [Numero] / [Forms]![LocalitàDati]![DivisoreCoefficiente]
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente] + 1 AS Coefficiente,
  Int(
    [Numero] / IIf(
      [Forms]![LocalitàDati]![DivisoreCoefficiente2] = 0,
      100, [Forms]![LocalitàDati]![DivisoreCoefficiente2]
    )
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente2] + 1 AS Coefficiente2
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        GareLocalità
        INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
      )
      INNER JOIN (
        (
          Categorie
          INNER JOIN MeetingAtleti ON (
            Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
          )
          AND (
            Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
          )
          AND (
            Categorie.Sesso = MeetingAtleti.Sesso
          )
        )
        INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![impostalocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodregSocietà],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  )
GROUP BY
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Categorie.Categoria,
  GareLocalità.Sesso,
  MeetingIscritti.FuoriGara
HAVING
  (
    (
      (MeetingIscritti.FuoriGara) = False
    )
  );
