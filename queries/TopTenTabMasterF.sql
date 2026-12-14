SELECT TOP 16
  qrySelezioneTopTenTabellareX.*
FROM
  qrySelezioneTopTenTabellareX
WHERE
  (
    (
      (
        qrySelezioneTopTenTabellareX.Sesso
      ) = "F"
    )
    AND (
      (
        qrySelezioneTopTenTabellareX.TipoAtleta
      ) = "M"
    )
  )
ORDER BY
  qrySelezioneTopTenTabellareX.Totale DESC;
