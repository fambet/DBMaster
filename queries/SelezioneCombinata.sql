PARAMETERS [forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long;
TRANSFORM
  Min(
    [Punteggio] & " - (" & IIf(
      [TempoGara] > 0,
      IIf(
        [TempoGara] >= 3600,
        Format(
          Int([TempoGara] / 3600),
          "0"
        )& " " & Format(
          Int(
            (
              [tempogara] - Format(
                Int([TempoGara] / 3600),
                "0"
              ) * 3600
            ) / 60
          ),
          "00"
        )& " " & Format(
          Int(
            [Tempogara] - Format(
              Int([TempoGara] / 3600),
              "0"
            ) * 3600 - Format(
              Int(
                (
                  [tempogara] - Format(
                    Int([TempoGara] / 3600),
                    "0"
                  ) * 3600
                ) / 60
              ),
              "00"
            ) * 60
          ),
          "00"
        )& " " & Format(
          (
            [TempoGara] - Int([TempoGara])
          ) * 100,
          "00"
        ),
        Format(
          Int(
            (
              [tempogara] - Format(
                Int([TempoGara] / 3600),
                "0"
              ) * 3600
            ) / 60
          ),
          "00"
        )& " " & Format(
          Int(
            [Tempogara] - Format(
              Int([TempoGara] / 3600),
              "0"
            ) * 3600 - Format(
              Int(
                (
                  [tempogara] - Format(
                    Int([TempoGara] / 3600),
                    "0"
                  ) * 3600
                ) / 60
              ),
              "00"
            ) * 60
          ),
          "00"
        )& " " & Format(
          (
            [TempoGara] - Int([TempoGara])
          ) * 100,
          "00"
        )
      ),
      [DescrizioneValidità]![Descrizione]
    )& ")"
  ) AS Valore
SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria AS Cat,
  Società.Società,
  Sum(MeetingIscrizioni.Punteggio) AS Totale
FROM
  (
    (
      (
        (
          MeetingAtleti
          INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
        )
        INNER JOIN MeetingIscrizioni ON (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        AND (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
      AND (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
    )
    INNER JOIN Società ON MeetingAtleti.CodSocietà = Società.CodSocietà
  )
  INNER JOIN DescrizioneValidità ON MeetingIscrizioni.EsitoGara = DescrizioneValidità.Opzione
WHERE
  (
    (
      (MeetingIscrizioni.IdGara) = "400mx"
      Or (MeetingIscrizioni.IdGara) = "100mx"
    )
  )
GROUP BY
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  Società.Società
PIVOT
  MeetingIscrizioni.IdGara;
