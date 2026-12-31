FROM debian:13-slim
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates curl libgssapi-krb5-2 fonts-noto-cjk fontconfig \
    && useradd -u 1000 -m tester && install -d -o 1000 -g 1000 /workspace
USER 1000:1000
ENV HOME=/home/tester
WORKDIR /workspace
CMD ["bash", "/repo/tests/sandbox.sh"]
