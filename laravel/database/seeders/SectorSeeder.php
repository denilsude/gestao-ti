<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;
use Illuminate\Support\Facades\DB;

class SectorSeeder extends Seeder
{
    public function run(): void
    {
        $sectors = [
            ['name' => 'INFORMÁTICA',  'description' => 'Setor de Tecnologia da Informação', 'location' => null, 'active' => true],
            ['name' => 'MARKET',       'description' => 'Setor de Marketing',                 'location' => null, 'active' => true],
            ['name' => 'RH',           'description' => 'Recursos Humanos',                   'location' => null, 'active' => true],
            ['name' => 'LOGÍSTICA',    'description' => 'Setor de Logística',                 'location' => null, 'active' => true],
            ['name' => 'FINANCEIRO',   'description' => 'Setor Financeiro',                   'location' => null, 'active' => true],
            ['name' => 'DIRETORIA',    'description' => 'Diretoria Geral',                    'location' => null, 'active' => true],
        ];

        foreach ($sectors as $sector) {
            DB::table('sectors')->insert(array_merge($sector, [
                'created_at' => now(),
                'updated_at' => now(),
            ]));
        }
    }
}
