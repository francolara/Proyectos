# Firma: FRANCO LARA - 05/12/2026 | Imagen de AdmFralsetech para Contabo: compilación .NET 10 y runtime sin privilegios.
FROM mcr.microsoft.com/dotnet/sdk:10.0 AS build
WORKDIR /src
COPY AdmFralsetech.Domain/AdmFralsetech.Domain.csproj AdmFralsetech.Domain/
COPY AdmFralsetech.Contracts/AdmFralsetech.Contracts.csproj AdmFralsetech.Contracts/
COPY AdmFralsetech.Application/AdmFralsetech.Application.csproj AdmFralsetech.Application/
COPY AdmFralsetech.Infrastructure/AdmFralsetech.Infrastructure.csproj AdmFralsetech.Infrastructure/
COPY AdmFralsetech.Web/AdmFralsetech.Web.csproj AdmFralsetech.Web/
RUN dotnet restore AdmFralsetech.Web/AdmFralsetech.Web.csproj
COPY AdmFralsetech.Domain/ AdmFralsetech.Domain/
COPY AdmFralsetech.Contracts/ AdmFralsetech.Contracts/
COPY AdmFralsetech.Application/ AdmFralsetech.Application/
COPY AdmFralsetech.Infrastructure/ AdmFralsetech.Infrastructure/
COPY AdmFralsetech.Web/ AdmFralsetech.Web/
RUN dotnet publish AdmFralsetech.Web/AdmFralsetech.Web.csproj -c Release --no-restore -o /out /p:UseAppHost=false

FROM mcr.microsoft.com/dotnet/aspnet:10.0 AS runtime
WORKDIR /app
RUN mkdir -p /var/lib/admfralsetech/keys && chown -R ${APP_UID}:${APP_UID} /var/lib/admfralsetech
COPY --from=build /out/ ./
ENV ASPNETCORE_HTTP_PORTS=8080 TZ=America/Lima
EXPOSE 8080
USER $APP_UID
ENTRYPOINT ["dotnet", "AdmFralsetech.Web.dll"]
