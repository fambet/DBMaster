UPDATE
  (
    GareLocalità
    INNER JOIN PuntiFina ON (
      GareLocalità.Sesso = PuntiFina.Sesso
    )
    AND (
      GareLocalità.IdVasca = PuntiFina.IdVasca
    )
    AND (
      GareLocalità.IdGara = PuntiFina.IdGara
    )
  )
  INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.PuntiTab = Int(
    1000 *(
      PuntiFina!TempoBase / Staffette!TempoStaffetta
    )^ 3
  ),
  Staffette.Punteggio = IIf(
    GareLocalità!PunteggioTab,
    Int(
      1000 *(
        PuntiFina!TempoBase / Staffette!TempoStaffetta
      )^ 3
    ),
    Staffette!Punteggio
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) = Forms!ImpostaLocalitàMeeting!CercaLocalità
    )
    And (
      (Staffette.EsitoGara) = 1
    )
    And (
      (Staffette.PuntiManuali) = False
    )
  );
