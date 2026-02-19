<?php

namespace App\Providers;

use App\Domain\Equipment\Repositories\EquipmentRepositoryInterface;
use App\Domain\Equipment\Repositories\MaintenanceRepositoryInterface;
use App\Domain\Equipment\Repositories\TransferRepositoryInterface;
use App\Infrastructure\Repositories\EloquentEquipmentRepository;
use App\Infrastructure\Repositories\EloquentMaintenanceRepository;
use App\Infrastructure\Repositories\EloquentTransferRepository;
use Illuminate\Support\ServiceProvider;

class RepositoryServiceProvider extends ServiceProvider
{
    public function register(): void
    {
        $this->app->bind(
            EquipmentRepositoryInterface::class,
            EloquentEquipmentRepository::class
        );

        $this->app->bind(
            TransferRepositoryInterface::class,
            EloquentTransferRepository::class
        );

        $this->app->bind(
            MaintenanceRepositoryInterface::class,
            EloquentMaintenanceRepository::class
        );
    }
}
