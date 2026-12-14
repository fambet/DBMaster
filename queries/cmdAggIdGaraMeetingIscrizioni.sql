UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.IdGara = [GareLocalità]![IdGara];
