# Build from the repository root:  docker build -f samples/DotOffice.Samples.Web/Dockerfile -t dotoffice-web .
# The image has no fonts of its own besides the ones copied here: output is the same wherever it runs.
FROM mcr.microsoft.com/dotnet/sdk:10.0 AS build
WORKDIR /src
COPY . .
RUN dotnet publish samples/DotOffice.Samples.Web -c Release -o /app

FROM mcr.microsoft.com/dotnet/aspnet:10.0
WORKDIR /app
COPY --from=build /app .
# Metric-compatible fonts for Calibri, Cambria, Arial, Times New Roman and Courier New (SIL OFL), from Debian.
RUN apt-get update && apt-get install -y --no-install-recommends fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation2 \
    && mkdir -p fonts && cp /usr/share/fonts/truetype/crosextra/*.ttf /usr/share/fonts/truetype/liberation2/*.ttf fonts/ \
    && apt-get purge -y fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation2 && rm -rf /var/lib/apt/lists/*
ENV ASPNETCORE_HTTP_PORTS=8080
EXPOSE 8080
ENTRYPOINT ["dotnet", "DotOffice.Samples.Web.dll"]
