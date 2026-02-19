<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Hash;

class UserGroupSeeder extends Seeder
{
    public function run(): void
    {
        DB::table('user_groups')->insert([
            ['group_name' => 'Administrador', 'group_level' => 1, 'group_status' => true, 'created_at' => now(), 'updated_at' => now()],
            ['group_name' => 'Operacional',   'group_level' => 2, 'group_status' => true, 'created_at' => now(), 'updated_at' => now()],
            ['group_name' => 'Visualizador',  'group_level' => 3, 'group_status' => true, 'created_at' => now(), 'updated_at' => now()],
        ]);
    }
}
