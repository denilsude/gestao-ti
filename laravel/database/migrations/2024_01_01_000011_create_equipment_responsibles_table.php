<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Responsáveis por equipamento.
 * Novo escopo: Definir responsáveis por equipamento.
 * Permite múltiplos responsáveis com papel definido.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::create('equipment_responsibles', function (Blueprint $table) {
            $table->id();
            $table->foreignId('equipment_id')->constrained('equipments')->cascadeOnDelete();
            $table->string('responsible_name', 150);
            $table->string('responsible_email', 150)->nullable();
            $table->string('responsible_phone', 30)->nullable();
            $table->string('role', 100)->nullable();               // ex: Usuário, Gestor, Técnico
            $table->foreignId('sector_id')->nullable()->constrained('sectors')->nullOnDelete();
            $table->boolean('is_primary')->default(false);         // responsável principal
            $table->date('assigned_at');                           // data de atribuição
            $table->date('unassigned_at')->nullable();             // data de desatribuição
            $table->string('notes', 255)->nullable();
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->timestamps();
        });
    }

    public function down(): void
    {
        Schema::dropIfExists('equipment_responsibles');
    }
};
