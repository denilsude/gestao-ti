<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;
use Illuminate\Support\Facades\DB;

class EquipmentSeeder extends Seeder
{
    public function run(): void
    {
        // Equipamentos de exemplo (baseados no legado)
        $equipments = [
            [
                'tombo'           => 801,
                'specifications'  => 'Notebook Dell Latitude 5420 - i5 11ª Gen, 8GB RAM, 256GB SSD',
                'obs'             => 'Equipamento em bom estado',
                'types_equip_id'  => 1, // Notebook
                'manufacturer_id' => 1, // DELL
                'situation_id'    => 1, // Operacional
                'serial_number'   => 'DL5420-001',
                'model'           => 'Latitude 5420',
                'warranty'        => '2025-12-31',
                'purchase_date'   => '2022-01-15',
                'purchase_value'  => 4500.00,
                'created_by'      => 1,
                'created_at'      => now(),
                'updated_at'      => now(),
            ],
            [
                'tombo'           => 802,
                'specifications'  => 'Nobreak APC 1500VA - 8 tomadas, proteção contra surtos',
                'obs'             => null,
                'types_equip_id'  => 7, // Nobreak
                'manufacturer_id' => 1, // DELL
                'situation_id'    => 1, // Operacional
                'serial_number'   => 'APC1500-001',
                'model'           => 'Back-UPS 1500VA',
                'warranty'        => '2024-06-30',
                'purchase_date'   => '2021-06-01',
                'purchase_value'  => 850.00,
                'created_by'      => 1,
                'created_at'      => now(),
                'updated_at'      => now(),
            ],
            [
                'tombo'           => 803,
                'specifications'  => 'Impressora HP LaserJet Pro M404dn - Laser Monocromática',
                'obs'             => 'Impressora do setor de RH',
                'types_equip_id'  => 3, // Impressora
                'manufacturer_id' => 3, // HP
                'situation_id'    => 1, // Operacional
                'serial_number'   => 'HP404-001',
                'model'           => 'LaserJet Pro M404dn',
                'warranty'        => '2025-03-15',
                'purchase_date'   => '2022-03-15',
                'purchase_value'  => 1200.00,
                'created_by'      => 1,
                'created_at'      => now(),
                'updated_at'      => now(),
            ],
        ];

        foreach ($equipments as $equipment) {
            DB::table('equipments')->insert($equipment);
        }

        // Transferências de exemplo
        DB::table('transfers')->insert([
            [
                'equipment_id'     => 1,
                'user_id'          => 1,
                'sector_id'        => 1, // INFORMÁTICA
                'notes'            => 'Alocação inicial',
                'status'           => 'active',
                'created_at'       => '2022-01-20 09:00:00',
                'updated_at'       => now(),
            ],
            [
                'equipment_id'     => 3,
                'user_id'          => 1,
                'sector_id'        => 3, // RH
                'notes'            => 'Impressora alocada para RH',
                'status'           => 'active',
                'created_at'       => '2022-03-20 10:30:00',
                'updated_at'       => now(),
            ],
        ]);

        // Responsáveis de exemplo
        DB::table('equipment_responsibles')->insert([
            [
                'equipment_id'      => 1,
                'responsible_name'  => 'Carlos André',
                'responsible_email' => 'carlos@empresa.com',
                'responsible_phone' => '(11) 99999-0001',
                'role'              => 'Usuário',
                'sector_id'         => 1,
                'is_primary'        => true,
                'assigned_at'       => '2022-01-20',
                'unassigned_at'     => null,
                'notes'             => null,
                'created_by'        => 1,
                'created_at'        => now(),
                'updated_at'        => now(),
            ],
        ]);

        // Manutenções de exemplo
        DB::table('maintenances')->insert([
            [
                'equipment_id'        => 1,
                'maintenance_type_id' => 1, // Preventiva
                'description'         => 'Limpeza e verificação geral do notebook',
                'technician'          => 'João Técnico',
                'company_service'     => null,
                'status'              => 'agendada',
                'scheduled_date'      => now()->addDays(30)->toDateString(),
                'completed_date'      => null,
                'cost'                => null,
                'notes'               => 'Manutenção preventiva semestral',
                'created_by'          => 1,
                'created_at'          => now(),
                'updated_at'          => now(),
            ],
        ]);
    }
}
