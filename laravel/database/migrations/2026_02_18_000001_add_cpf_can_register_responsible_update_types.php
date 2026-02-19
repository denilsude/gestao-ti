<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Schema;

return new class extends Migration
{
    public function up(): void
    {
        // Adiciona campos na tabela users
        Schema::table('users', function (Blueprint $table) {
            $table->string('cpf', 14)->nullable()->unique()->after('username');
            $table->unsignedBigInteger('department_id')->nullable()->after('cpf');
            $table->boolean('can_register')->default(true)->after('status');

            $table->foreign('department_id')
                  ->references('id')
                  ->on('sectors')
                  ->nullOnDelete();
        });

        // Desativa "Gravador externo de CD/DVD"
        DB::table('types_equips')
            ->where('name', 'Gravador externo de CD/DVD')
            ->update(['active' => false]);

        // Adiciona "Ar condicionado" se não existir
        if (!DB::table('types_equips')->where('name', 'Ar condicionado')->exists()) {
            DB::table('types_equips')->insert([
                'name'       => 'Ar condicionado',
                'icon'       => 'thermometer',
                'active'     => true,
                'created_at' => now(),
                'updated_at' => now(),
            ]);
        }
    }

    public function down(): void
    {
        Schema::table('users', function (Blueprint $table) {
            $table->dropForeign(['department_id']);
            $table->dropColumn(['cpf', 'department_id', 'can_register']);
        });

        DB::table('types_equips')->where('name', 'Ar condicionado')->delete();
        DB::table('types_equips')
            ->where('name', 'Gravador externo de CD/DVD')
            ->update(['active' => true]);
    }
};
