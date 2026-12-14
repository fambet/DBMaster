UPDATE
  MeetingAtleti
SET
  MeetingAtleti.CodiceAtleta = Format([CODICEATLETA], ">"),
  MeetingAtleti.Atleta = StrConv(
    delspazi([atleta]),
    3
  ),
  MeetingAtleti.Cognome = StrConv(
    delspazi([cognome]),
    1
  ),
  MeetingAtleti.Nome = StrConv(
    delspazi([nome]),
    1
  ),
  MeetingAtleti.CodiceRegione = StrConv([codiceregione], 1)
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Is Not Null
    )
    AND (
      (MeetingAtleti.Atleta) Is Not Null
    )
    AND (
      (MeetingAtleti.Cognome) Is Not Null
    )
    AND (
      (MeetingAtleti.Nome) Is Not Null
    )
  );
