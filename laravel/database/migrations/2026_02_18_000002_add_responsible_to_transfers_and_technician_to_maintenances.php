<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

return new class extends Migration
{
    public function up(): void
    {
        // Adiciona responsável direto na localização (transfer)
        Schema::table('transfers', function (Blueprint $table) {
            $table->unsignedBigInteger('responsible_user_id')->nullable()->after('sector_id');

            $table->foreign('responsible_user_id')
                  ->references('id')
                  ->on('users')
                  ->nullOnDelete();
        });

        // Adiciona suporte a técnico interno na manutenção
        Schema::table('maintenances', function (Blueprint $table) {
            $table->enum('technician_type', ['interno', 'externo'])->default('externo')->after('technician');
            $table->unsignedBigInteger('technician_user_id')->nullable()->after('technician_type');

            $table->foreign('technician_user_id')
                  ->references('id')
                  ->on('users')
                  ->nullOnDelete();
        });
    }

    public function down(): void
    {
        Schema::table('maintenances', function (Blueprint $table) {
            $table->dropForeign(['technician_user_id']);
            $table->dropColumn(['technician_type', 'technician_user_id']);
        });

        Schema::table('transfers', function (Blueprint $table) {
            $table->dropForeign(['responsible_user_id']);
            $table->dropColumn('responsible_user_id');
        });
    }
};
