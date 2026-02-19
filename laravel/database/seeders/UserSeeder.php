<?php

namespace Database\Seeders;

use Illuminate\Database\Seeder;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Hash;

class UserSeeder extends Seeder
{
    public function run(): void
    {
        DB::table('users')->insert([
            [
                'name'       => 'Administrador',
                'username'   => 'admin',
                'email'      => 'admin@gestao-ti.local',
                'password'   => Hash::make('admin@2024'),
                'user_level' => 1,
                'image'      => 'no_image.jpg',
                'status'     => true,
                'last_login' => null,
                'created_at' => now(),
                'updated_at' => now(),
            ],
            [
                'name'       => 'Usuário Operacional',
                'username'   => 'operacional',
                'email'      => 'operacional@gestao-ti.local',
                'password'   => Hash::make('operacional@2024'),
                'user_level' => 2,
                'image'      => 'no_image.jpg',
                'status'     => true,
                'last_login' => null,
                'created_at' => now(),
                'updated_at' => now(),
            ],
        ]);
    }
}
