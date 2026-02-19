<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Relatórios salvos do sistema.
 * Novo escopo: Relatório completo do inventário atual.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::create('reports', function (Blueprint $table) {
            $table->id();
            $table->string('name', 150);
            $table->string('type', 50);                            // inventory, transfer, maintenance
            $table->json('filters')->nullable();                   // filtros aplicados
            $table->string('file_path', 255)->nullable();          // caminho do arquivo gerado
            $table->enum('status', ['pending', 'processing', 'done', 'failed'])->default('pending');
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->timestamps();
        });
    }

    public function down(): void
    {
        Schema::dropIfExists('reports');
    }
};
