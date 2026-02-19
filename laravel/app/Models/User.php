<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Factories\HasFactory;
use Illuminate\Database\Eloquent\Relations\HasMany;
use Illuminate\Foundation\Auth\User as Authenticatable;
use Illuminate\Notifications\Notifiable;
use Laravel\Sanctum\HasApiTokens;

class User extends Authenticatable
{
    use HasApiTokens, HasFactory, Notifiable;

    protected $fillable = [
        'name', 'username', 'cpf', 'email', 'password',
        'user_level', 'department_id', 'image',
        'status', 'can_register', 'last_login',
    ];

    protected $hidden = ['password', 'remember_token'];

    protected $casts = [
        'email_verified_at' => 'datetime',
        'last_login'        => 'datetime',
        'password'          => 'hashed',
        'status'            => 'boolean',
        'can_register'      => 'boolean',
    ];

    public function group()
    {
        return $this->belongsTo(UserGroup::class, 'user_level', 'group_level');
    }

    public function department()
    {
        return $this->belongsTo(Sector::class, 'department_id');
    }

    public function equipmentsCreated(): HasMany
    {
        return $this->hasMany(Equipment::class, 'created_by');
    }

    /** Localizações ativas onde este usuário é o responsável */
    public function activeTransfers(): HasMany
    {
        return $this->hasMany(Transfer::class, 'responsible_user_id')
                    ->where('status', 'active');
    }

    public function isAdmin(): bool
    {
        return $this->user_level === 1;
    }

    public function isActive(): bool
    {
        return $this->status === true;
    }

    public function canRegister(): bool
    {
        return $this->can_register === true;
    }
}
