# Política de privacidad

Esta aplicación (rclone, configurada para el proyecto Convocatorias) sube a la cuenta personal de Google Drive del titular los archivos generados por un proceso de consolidación de convocatorias de empleo públicas.

## Datos a los que accede

- **Cuenta de Google:** se usa una autorización OAuth para acceder a Google Drive. La aplicación no lee ni guarda la contraseña.
- **Archivos de Google Drive:** solo se escriben archivos dentro de la carpeta `Convocatorias` (base de datos, hojas de Excel y registros de ejecución). No se leen otros archivos de la cuenta.

## Uso de los datos

Los datos se usan únicamente para guardar los resultados del proceso y permitir que el proceso continúe en la siguiente ejecución. No se venden, no se comparten con terceros y no se usan con fines publicitarios.

## Almacenamiento

La información se guarda en la cuenta de Google Drive del titular. El token de acceso se guarda como secreto cifrado en la configuración del repositorio de GitHub.

## Revocar el acceso

Puedes revocar en cualquier momento el acceso de esta aplicación desde https://myaccount.google.com/permissions. Al revocarlo, el proceso dejará de poder escribir en Google Drive.

## Contacto

lanticona@gmail.com

*Última actualización: diciembre de 2026.*
