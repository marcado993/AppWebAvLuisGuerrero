# Etapa 1: compila y publica con el SDK
FROM mcr.microsoft.com/dotnet/sdk:10.0 AS build
WORKDIR /src
# Se copia primero el .csproj para reutilizar la caché de paquetes NuGet
COPY MicroserviceSongControllerV5.csproj .
RUN dotnet restore
COPY . .
RUN dotnet publish -c Release -o /app --no-restore

# Etapa 2: imagen final, solo con el runtime
FROM mcr.microsoft.com/dotnet/aspnet:10.0
WORKDIR /app
COPY --from=build /app .
# Usuario sin privilegios incluido en la imagen oficial
USER $APP_UID
EXPOSE 8080
ENTRYPOINT ["dotnet", "MicroserviceSongControllerV5.dll"]
