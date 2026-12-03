# Linux with a virtual display, for running the end-to-end tests without opening windows on your own screen.
FROM mcr.microsoft.com/playwright:v1.65.2-noble
RUN apt-get update -qq && apt-get install -y -qq xvfb libgtk-3-0t64 libnss3 libasound2t64 libgbm1 libxss1 >/dev/null && rm -rf /var/lib/apt/lists/*
WORKDIR /work
