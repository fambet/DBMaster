SELECT
  TabMenuLegacyConfig.ID,
  TabMenuLegacyConfig.IDPadre,
  TabMenuLegacyConfig.Caption,
  TabMenuLegacyConfig.TagNuovo,
  TabMenuLegacyConfig.TipoControlloCodice,
  TabMenuLegacyConfig.OrdineVisualizzazione,
  TabMenuLegacyConfig.SoloInManutenzione,
  TabMenuLegacyConfig.RichiedeManifestazione,
  PercorsoGerarchicoMenu([ID]) AS Percorso,
  ChiaveOrdineGerarchicoMenu([ID]) AS ChiaveOrdine,
  Switch(
    [TipoControlloCodice] = 1, "Comando",
    [TipoControlloCodice] = 10
    And [IDPadre] Is Null,
    "Menu principale", [TipoControlloCodice] = 10,
    "Sottomenu", True, "Altro"
  ) AS TipoDescrizione,
  TabMenuLegacyConfig.DaGestire
FROM
  TabMenuLegacyConfig
WHERE
  (
    (
      (TabMenuLegacyConfig.TagNuovo) Is Not Null
    )
    AND (
      (
        Len(
          Trim([TagNuovo])
        )
      ) > 0
    )
    AND (
      (TabMenuLegacyConfig.StatoVoce) Is Null
      Or (TabMenuLegacyConfig.StatoVoce) <> 'DISMESSA'
    )
  )
ORDER BY
  ChiaveOrdineGerarchicoMenu([ID]);
