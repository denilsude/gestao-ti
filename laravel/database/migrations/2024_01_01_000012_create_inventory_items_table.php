<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Inventário de componentes e periféricos de TI.
 * Migrado do banco legado: cpu, notebook, monitor, mouse, teclado, impressora, disco, componentes.
 * Consolidado em uma única tabela normalizada com tipo e especificações JSON.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::create('inventory_items', function (Blueprint $table) {
            $table->id();
            $table->string('category', 50);                        // cpu, notebook, monitor, etc.
            $table->string('brand', 100);                          // MARCA
            $table->string('model', 100);                          // MODELO
            $table->string('serial', 100)->nullable();             // SERIE
            $table->json('specifications')->nullable();            // specs específicas por categoria (JSON)
            $table->unsignedInteger('quantity_total')->default(0); // quantidade total
            $table->unsignedInteger('quantity_available')->default(0); // quantidade disponível
            $table->text('obs')->nullable();                       // OBS
            $table->boolean('active')->default(true);
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->foreignId('updated_by')->nullable()->constrained('users')->nullOnDelete();
            $table->timestamps();

            $table->index('category');
        });

        Schema::create('inventory_movements', function (Blueprint $table) {
            $table->id();
            $table->foreignId('inventory_item_id')->constrained('inventory_items')->cascadeOnDelete();
            $table->enum('type', ['entrada', 'saida'])->default('saida');
            $table->unsignedInteger('quantity');
            $table->string('destination', 150)->nullable();        // destino (setor/pessoa)
            $table->string('notes', 255)->nullable();
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->timestamp('created_at')->useCurrent();
        });
    }

    public function down(): void
    {
        Schema::dropIfExists('inventory_movements');
        Schema::dropIfExists('inventory_items');
    }
};
