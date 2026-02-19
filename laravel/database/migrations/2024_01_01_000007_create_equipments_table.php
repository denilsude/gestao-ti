<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

return new class extends Migration
{
    public function up(): void
    {
        Schema::create('equipments', function (Blueprint $table) {
            $table->id();
            $table->integer('tombo')->unique();                       // número de patrimônio
            $table->string('specifications', 250);                    // especificações
            $table->string('obs', 250)->nullable();                   // observações
            $table->foreignId('types_equip_id')->constrained('types_equips')->restrictOnDelete();
            $table->foreignId('manufacturer_id')->constrained('manufacturers')->restrictOnDelete();
            $table->foreignId('situation_id')->constrained('situations')->restrictOnDelete();
            $table->date('warranty')->nullable();                     // garantia
            $table->string('serial_number', 100)->nullable();        // número de série
            $table->string('model', 100)->nullable();                 // modelo
            $table->decimal('purchase_value', 10, 2)->nullable();    // valor de compra
            $table->date('purchase_date')->nullable();                // data de compra
            $table->foreignId('created_by')->constrained('users')->restrictOnDelete();
            $table->foreignId('updated_by')->nullable()->constrained('users')->nullOnDelete();
            $table->timestamps();
        });
    }

    public function down(): void
    {
        Schema::dropIfExists('equipments');
    }
};
