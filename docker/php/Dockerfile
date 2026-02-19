FROM php:8.2-apache

# System dependencies
RUN apt-get update && apt-get install -y \
    git \
    curl \
    libpng-dev \
    libjpeg-dev \
    libfreetype6-dev \
    libzip-dev \
    libonig-dev \
    libicu-dev \
    unzip \
    && rm -rf /var/lib/apt/lists/*

# PHP extensions required by Laravel
RUN docker-php-ext-configure gd --with-freetype --with-jpeg \
    && docker-php-ext-install -j$(nproc) \
        pdo \
        pdo_mysql \
        mbstring \
        exif \
        pcntl \
        bcmath \
        gd \
        zip \
        intl \
        opcache

# Redis extension
RUN pecl install redis && docker-php-ext-enable redis

# Apache config
RUN a2enmod rewrite
RUN sed -ri 's/AllowOverride None/AllowOverride All/g' /etc/apache2/apache2.conf

# Apache DocumentRoot → Laravel public/
RUN sed -ri 's|/var/www/html|/var/www/html/public|g' /etc/apache2/sites-available/000-default.conf

# PHP dev settings
RUN echo "display_errors=On"  >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "error_reporting=E_ALL" >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "log_errors=On"    >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "memory_limit=256M" >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "upload_max_filesize=50M" >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "post_max_size=50M" >> /usr/local/etc/php/conf.d/laravel.ini \
    && echo "date.timezone=America/Sao_Paulo" >> /usr/local/etc/php/conf.d/laravel.ini

WORKDIR /var/www/html

# Entrypoint (aguarda DB, migrations, seeds, storage:link)
COPY entrypoint.sh /usr/local/bin/entrypoint.sh
RUN chmod +x /usr/local/bin/entrypoint.sh

ENTRYPOINT ["/usr/local/bin/entrypoint.sh"]
