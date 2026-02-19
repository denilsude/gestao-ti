<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;

class DatabaseSeeder extends Seeder
{
    /**
     * Seed the application's database.
     * Order matters due to foreign key constraints.
     */
    public function run(): void
    {
        $this->call([
            UserGroupSeeder::class,     // 1. grupos de usuário
            UserSeeder::class,          // 2. usuários (depende de user_groups)
            SectorSeeder::class,        // 3. setores
            ReferenceDataSeeder::class, // 4. fabricantes, situações, tipos, tipos manutenção
            EquipmentSeeder::class,     // 5. equipamentos, transferências, responsáveis, manutenções
        ]);
    }
}
