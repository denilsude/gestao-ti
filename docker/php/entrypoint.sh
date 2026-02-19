#!/bin/bash
set -e

DB_HOST="${DB_HOST:-db}"
DB_PORT="${DB_PORT:-3306}"

# Aguarda o MySQL aceitar conexões TCP
echo "[entrypoint] Aguardando banco de dados em ${DB_HOST}:${DB_PORT}..."
until (exec 3<>"/dev/tcp/${DB_HOST}/${DB_PORT}") 2>/dev/null; do
    echo "[entrypoint] Porta ${DB_PORT} não disponível ainda, aguardando..."
    sleep 2
done
exec 3>&- 2>/dev/null || true
echo "[entrypoint] MySQL disponível. Aguardando inicialização completa..."
sleep 3

# Permissões de storage e cache
chown -R www-data:www-data /var/www/html/storage /var/www/html/bootstrap/cache 2>/dev/null || true
chmod -R 775 /var/www/html/storage /var/www/html/bootstrap/cache 2>/dev/null || true

# Symlink de storage
if [ ! -L /var/www/html/public/storage ]; then
    echo "[entrypoint] Criando symlink de storage..."
    php /var/www/html/artisan storage:link --force 2>/dev/null || true
fi

# Rodar migrations (idempotente)
echo "[entrypoint] Rodando migrations..."
php /var/www/html/artisan migrate --force

# Rodar seeds apenas uma vez (usa arquivo de flag no storage)
SEED_FLAG="/var/www/html/storage/.seeded"
if [ ! -f "$SEED_FLAG" ]; then
    echo "[entrypoint] Populando banco com dados iniciais..."
    php /var/www/html/artisan db:seed --force && touch "$SEED_FLAG"
    echo "[entrypoint] Seeds concluídas."
else
    echo "[entrypoint] Banco já populado (flag encontrada), seeds ignoradas."
fi

# Cache de configuração e rotas para melhor performance
echo "[entrypoint] Otimizando aplicação..."
php /var/www/html/artisan config:cache 2>/dev/null || true
php /var/www/html/artisan route:cache 2>/dev/null || true
php /var/www/html/artisan view:cache 2>/dev/null || true

echo "[entrypoint] Iniciando Apache..."
exec apache2-foreground
