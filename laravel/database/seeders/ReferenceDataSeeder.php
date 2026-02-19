<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;
use Illuminate\Support\Facades\DB;

class ReferenceDataSeeder extends Seeder
{
    public function run(): void
    {
        // Fabricantes (legado)
        $manufacturers = [
            ['name' => 'DELL',   'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.dell.com', 'active' => true],
            ['name' => 'Lenovo', 'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.lenovo.com', 'active' => true],
            ['name' => 'HP',     'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.hp.com', 'active' => true],
            ['name' => 'RICOH',  'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.ricoh.com', 'active' => true],
            ['name' => 'Cisco',  'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.cisco.com', 'active' => true],
            ['name' => 'Apple',  'contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.apple.com', 'active' => true],
            ['name' => 'Samsung','contact_email' => null, 'contact_phone' => null, 'website' => 'https://www.samsung.com', 'active' => true],
        ];

        foreach ($manufacturers as $m) {
            DB::table('manufacturers')->insert(array_merge($m, ['created_at' => now(), 'updated_at' => now()]));
        }

        // Situações (legado)
        $situations = [
            ['name' => 'Operacional', 'color' => '#28a745', 'active' => true],
            ['name' => 'Parado',      'color' => '#ffc107', 'active' => true],
            ['name' => 'Furtado',     'color' => '#dc3545', 'active' => true],
            ['name' => 'Inservível',  'color' => '#6c757d', 'active' => true],
            ['name' => 'Em Manutenção','color' => '#17a2b8', 'active' => true],
        ];

        foreach ($situations as $s) {
            DB::table('situations')->insert(array_merge($s, ['created_at' => now(), 'updated_at' => now()]));
        }

        // Tipos de equipamento (legado completo)
        $types = [
            ['name' => 'Notebook',                  'icon' => 'laptop',          'active' => true],
            ['name' => 'Computador PC',              'icon' => 'desktop',         'active' => true],
            ['name' => 'Impressora',                 'icon' => 'print',           'active' => true],
            ['name' => 'Scanner',                    'icon' => 'scanner',         'active' => true],
            ['name' => 'Smartphone',                 'icon' => 'smartphone',      'active' => true],
            ['name' => 'Estabilizador',              'icon' => 'power',           'active' => true],
            ['name' => 'Nobreak',                    'icon' => 'battery-charging','active' => true],
            ['name' => 'Switch',                     'icon' => 'router',          'active' => true],
            ['name' => 'Hub',                        'icon' => 'hub',             'active' => true],
            ['name' => 'Gravador externo de CD/DVD', 'icon' => 'album',           'active' => true],
            ['name' => 'All in One',                 'icon' => 'monitor',         'active' => true],
            ['name' => 'Monitor',                    'icon' => 'monitor',         'active' => true],
            ['name' => 'Servidor',                   'icon' => 'dns',             'active' => true],
            ['name' => 'Access Point',               'icon' => 'wifi',            'active' => true],
            ['name' => 'Projetor',                   'icon' => 'videocam',        'active' => true],
            ['name' => 'Tablet',                     'icon' => 'tablet',          'active' => true],
        ];

        foreach ($types as $t) {
            DB::table('types_equips')->insert(array_merge($t, ['created_at' => now(), 'updated_at' => now()]));
        }

        // Tipos de manutenção
        $maintenanceTypes = [
            ['name' => 'Preventiva',    'description' => 'Manutenção preventiva periódica',    'interval_days' => 180, 'active' => true],
            ['name' => 'Corretiva',     'description' => 'Manutenção corretiva após falha',    'interval_days' => null, 'active' => true],
            ['name' => 'Limpeza',       'description' => 'Limpeza interna e externa',          'interval_days' => 90,  'active' => true],
            ['name' => 'Atualização',   'description' => 'Atualização de software/firmware',   'interval_days' => 365, 'active' => true],
            ['name' => 'Calibração',    'description' => 'Calibração de equipamentos',         'interval_days' => 365, 'active' => true],
        ];

        foreach ($maintenanceTypes as $mt) {
            DB::table('maintenance_types')->insert(array_merge($mt, ['created_at' => now(), 'updated_at' => now()]));
        }
    }
}
