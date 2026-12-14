UPDATE
  ImportOnlineNew
SET
  ImportOnlineNew.Cognome = Format(
    CambiaAccento([Cognome]),
    ">"
  ),
  ImportOnlineNew.Nome = Format(
    CambiaAccento([Nome]),
    ">"
  );
