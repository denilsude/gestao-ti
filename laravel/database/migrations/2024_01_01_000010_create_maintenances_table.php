<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Cronograma de manutenção preventiva de equipamentos.
 * Novo escopo: Estabelecer cronograma de manutenção preventiva.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::create('maintenance_types', function (Blueprint $table) {
            $table->id();
            $table->string('name', 100);                  // ex: Preventiva, Corretiva, Limpeza
            $table->string('description', 255)->nullable();
            $table->unsignedInteger('interval_days')->nullable(); // intervalo padrão em dias
            $table->boolean('active')->default(true);
            $table->timestamps();
        });

        Schema::create('maintenances', function (Blueprint $table) {
            $table->id();
            $table->foreignId('equipment_id')->constrained('equipments')->cascadeOnDelete();
            $table->foreignId('maintenance_type_id')->constrained('maintenance_types')->restrictOnDelete();
            $table->string('description', 500)->nullable();
            $table->string('technician', 150)->nullable();         // técnico responsável
            $table->string('company_service', 150)->nullable();    // empresa de serviço
            $table->enum('status', ['agendada', 'em_andamento', 'concluida', 'cancelada'])->default('agendada');
            $table->date('scheduled_date');                        // data agendada
            $table->date('completed_date')->nullable();            // data de conclusão
            $table->decimal('cost', 10, 2)->nullable();            // custo da manutenção
            $table->text('notes')->nullable();                     // observações
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->foreignId('updated_by')->nullable()->constrained('users')->nullOnDelete();
            $table->timestamps();
        });
    }

    public function down(): void
    {
        Schema::dropIfExists('maintenances');
        Schema::dropIfExists('maintenance_types');
    }
};
