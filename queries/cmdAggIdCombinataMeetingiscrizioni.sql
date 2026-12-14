UPDATE
  (
    GareLocalità
    INNER JOIN DefCombinata ON (
      GareLocalità.IdLocalità = DefCombinata.IdLocalità
    )
    AND (
      GareLocalità.IdGara = DefCombinata.IdGara
    )
  )
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.IdCombinata = [DefCombinata]![IdCombinata];
