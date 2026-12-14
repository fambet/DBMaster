UPDATE
  ImportOnlineNew
SET
  ImportOnlineNew.GaraFin = Format(ImportOnlineNew!garafin, "00"),
  ImportOnlineNew.Cognome = StrConv([Cognome], 3),
  ImportOnlineNew.Nome = StrConv([nome], 3),
  ImportOnlineNew.TipoAtleta = IIf(
    [CategoriaAtleta] Like "M*", "M", "A"
  )
WHERE
  (
    (
      (ImportOnlineNew.Staffetta) = 0
    )
  );
