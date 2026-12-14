SELECT TOP 16
  qrySelezioneTopTenTabellareX.*
FROM
  qrySelezioneTopTenTabellareX
WHERE
  (
    (
      (
        qrySelezioneTopTenTabellareX.Sesso
      ) = "M"
    )
    AND (
      (
        qrySelezioneTopTenTabellareX.TipoAtleta
      ) = "A"
    )
  )
ORDER BY
  qrySelezioneTopTenTabellareX.Totale DESC;
